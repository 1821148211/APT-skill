"""Check dependencies, extract the portable example or run an academic-ppt-formal CLI."""
import argparse
import runpy
import sys
from pathlib import Path


SCRIPTS = Path(__file__).resolve().parent
TOOLS = (
    'locate', 'contrast', 'rehearse', 'brief', 'design', 'compare_layout', 'package_release', 'review_story',
    'audit_native_content',
    'check_pptx_style',
    'check_visible_spacing',
    'finish_blue', 'close_review',
    'review_body',
    'layout_metrics',
    'measure_row_centers',
    'measure_pdf_edges',
    'measure_slide_layout',
    'recipient_delivery',
    'structural_revision',
    'template_guard',
    'textbox_geometry',
    'wps_edit_probe',
)


def scene_titles():
    import re
    ref=(SCRIPTS.parent/'references'/'talks.md').read_text('utf8')
    return {s.split()[0]:s for s in re.findall(r'^### ([a-z]+ .+)$',ref,re.M)}



def guide_section(body,title):
    """Read a real Markdown section without treating comments in code as headings."""
    import re
    fence=None
    matched=False
    out=[]
    for line in body.splitlines():
        mark=re.match(r'^ {0,3}(`{3,}|~{3,})(.*)$',line)
        if mark:
            if fence is None:
                fence=mark[1]
            elif mark[1][0]==fence[0] and len(mark[1])>=len(fence) and not mark[2].strip():
                fence=None
        head=re.match(r'^#{1,3} (.+?)\s*$',line) if not fence else None
        if head:
            if matched:break
            matched=head[1]==title
        elif matched:out.append(line)
    if not matched:raise KeyError(title)
    return '\n'.join(out).strip()


def guide_read(doc,title):
    """Find a reference by file stem and an exact heading, without dumping unrelated sections."""
    import re
    if not re.fullmatch('[a-z][a-z_-]*',doc):raise ValueError('文档名用 references 中的文件主名，不含 .md')
    path=SCRIPTS.parent/'references'/(doc+'.md')
    try:return guide_section(path.read_text(encoding='utf8'),title)
    except KeyError:raise ValueError(f'Missing section {doc}.md / {title}') from None


def guide(mode='portable',stage=None,scenes=()):
    """Read the operative sections from the installed references without changing files."""
    import re
    if mode not in ('custom','blue','portable'):
        raise ValueError('guide requires custom, blue or portable')
    from functools import lru_cache
    @lru_cache(None)
    def document(doc):
        return (SCRIPTS.parent/'references'/(doc+'.md')).read_text(encoding='utf8')
    def section(doc,title):
        try:return guide_section(document(doc),title)
        except KeyError:raise ValueError(f'Missing section {doc}.md / {title}') from None
    def show(doc,title):
        body=section(doc,title)
        if doc=='tools' and mode=='custom':
            body=body.replace('check/deck.pptx','talk.pptx').replace('check/deck.pdf','talk.pdf')
            body=body.replace('对照 story.json 的 read_through 和 link','对照原证据提纲和每页读法')
        if doc=='tools' and mode=='blue':
            body=body.replace('--mode portable ', '--mode "$mode" ')
        print(f'\n[{doc}.md / {title}]\n{body}')
    def optional(trigger,doc,title):
        section(doc,title)
        print(f'{trigger}时查 references/{doc}.md / {title}')
    print('丰富版 · '+mode+' · 按实际产物检查进度。指南不生成文件或签发验收。')
    print('技能目录 S =',SCRIPTS.parent)
    print('在工作区运行。PowerShell 用 $s = (Resolve-Path "技能目录").Path，Bash 用 s="/path/to/skill" 并按环境将 python 换为 python3。首次运行 python -B -X utf8 "$s/scripts/run.py" doctor。')
    if stage in (None,'content'):
        if mode=='custom':
            show('templates','模板与正文分工')
        elif mode=='blue':
            show('templates','模板流程')
            show('templates','找到正确的原件')
            print('外置根目录示例，替换为实际路径。PowerShell 用 $env:ACADEMIC_PPT_FORMAL_ASSETS = "D:/模板"，Bash 用 export ACADEMIC_PPT_FORMAL_ASSETS="/path/to/assets"。')
        else:
            print('无模板通用稿用 Deck(portable=True)，完整稿另传标题。')
        show('talks','先分清交付物')
        optional('有任务书、页数、时长、备注或模板映射要求，排页前','tools','任务复核')
        titles=scene_titles()
        if not scenes:
            print('按目的选取 talks.md 的对应段，重复 --scene 可读多段：'+'，'.join(titles.values()))
        for name in dict.fromkeys(scenes):
            if name not in titles:raise ValueError('未知任务 '+name)
            show('talks',titles[name])
        show('talks','组织整稿')
        show('fieldwork','判断从哪里来')
        optional('按多条件复算、换权重或评估缺测影响','contrast','从原表复算')
        optional('分子与原报正比值换算不符','contrast','检查比值的分母')
        print('先交代研究对象、问题与比较条件。术语首次出现时解释。关键读数带单位、基准、样本量及口径，结论留适用范围。')
        optional('听众跨专业、术语较多或需补充背景','content_structure','让初读者听懂')
        optional('整稿、文献汇报或跨页重组','content_structure','从原文到连讲')
        show('fieldwork','从原件到一份提纲')
        optional('CSV 原表、csv_rows、占比或判定','evidence_review','先定内容再选版')
        optional('绑定表格、原生图、双表 table_side 或双图 chart_side','evidence_review','把关键读数和对象一起核对')
        if mode=='custom':
            print('自带模板的完整制作同样按提纲执行 flow plan。原件放在每个 evidence 的 source_refs，页纲另核实际对象。')
        optional('绑定原图、指定图序或记录组合','evidence_review','提前登记不能丢的视觉关系')
        optional('工况复算和换算','evidence_review','工况与复算')
        optional('多项研究拆合或指定页数','content_structure','分配每页信息量')
        optional('使用论文图或 PDF 原件','tools','论文素材复用')
        optional('撰写上屏文字','content_structure','哪些话留在页上')
    if stage in (None,'layout'):
        show('composition','证据与画面')
        show('fieldwork','做一次最难的比较')
        show('fieldwork','先让读者看见差别')
        optional('挑选构图或部件、核适用条件','layout_choices','原生部件库')
        show('content_structure','按关系组织证据组')
        show('layout_choices','整稿连翻与重复构图')
        optional('多图、文字不齐或空间不足','layout_choices','空间预算与改写')
        optional('涉及特定图形、归属、量名或多图','layout_choices','从证据展开构图')
        optional('涉及多任务、流程、共享配置、定位或多维判断','layout_choices','同一份材料，怎样按问题选部件')
        show('layout_choices','代表页怎样才算排好')
        optional('多组证据或需要边界','layout_choices','外框和标记各管什么')
        optional('多个对齐轴','layout_choices','同级对齐与版心利用')
    if stage in (None,'build'):
        print('运行 run.py flow build 时已载入本份脚本。初步试排可在自己的脚本中显式指定这份 scripts 路径。')
        if mode=='custom':
            show('templates','自带模板正文实施')
            show('tools','自带模板页纲')
        else:
            if mode=='blue':
                print('from rich_deck import Deck。节选 d=Deck()，完整非单篇 d=Deck(标题)，完整单篇另传 paper。先核外置资产，见 references/templates.md / 模板流程。')
                optional('完整单篇','native_workflow','蓝稿单篇构造')
                optional('单篇导读','templates','配套蓝色单篇固定导读')
            else:
                print('from rich_deck import Deck。节选 d=Deck(portable=True)，完整稿 d=Deck(标题, portable=True)。要逐页讲稿时给 Deck 加 cover_notes，给 body 加 notes。')
                optional('首次试做','native_workflow','一个能运行的正文示例')
        show('authoring','强制与条件必做')
        if mode!='custom':show('fieldwork','从提纲写到正文')
        optional('多面板、原图标注和局部放大','fieldwork','原图与局部')
        optional('离散状态交叉核对','native_workflow','分类状态矩阵')
        print('查当前版本的真实签名和用法：run.py design --api 部件名。双图同量同轴 paired_bars，两三项独立图证 evidence_columns。')
        optional('多个独立对象共用一个已知上限或下限，查 threshold_plot','fieldwork','判据与独立观测')
        optional('同序双图或两三项独立图证','fieldwork','两种并排读法')
        optional('单图两值或共用条件分组，用 figure_readings 或 comparison_rows','native_workflow','首稿组合')
        optional('编号解读、逐行对照、共题双栏 compose(...,shared_title=共同任务) 或独立双栏','native_workflow','复杂旁注')
        optional('实际图幅、分组括号或双指标对照','native_workflow','按证据试排')
        show('authoring','构图前核对')
        if mode=='custom':
            show('templates','在模板正文页使用同一套部件')
            optional('使用原生部件组合','native_workflow','按内容组合原生部件')
            optional('需核部件参数','native_workflow','原生对象登记')
        else:
            optional('制作组合证据页','native_workflow','按内容组合原生部件')
            optional('自写对象或使用角色例外','native_workflow','原生对象登记')
            for name in ('每页怎样登记','页面与对象接口'):
                show('native_workflow',name)
        optional('独立读数、并列或传递','native_workflow','并列、读数与流程')
        optional('处理链、分支或反馈','native_workflow','流程节点与回线')
        optional('多图或定位','native_workflow','对齐、图题与图内定位')
        optional('图内回指','native_workflow','图中定位与分项说明')
        optional('双栏各自成组','native_workflow','独立双栏示例')
        optional('原生柱图','evidence_review','正负值与同尺度对读')
        optional('类别估计与上下界，用 interval_plot','native_workflow','估计值与区间图')
    if stage in (None,'review'):
        show('fieldwork','上台前倒查')
        show('tools','读者复核')
        optional('需 WPS 后台实际改字、另存和重开抽验，用 wps_edit_probe','diagnostics','实页与实键记录')
        optional('出现留白或表格提示','tools','留白与表格复核')
        if mode=='custom':
            show('tools','自带模板验收')
            optional('核页号、来源和读法','tools','自带模板页纲')
        else:
            if mode=='blue':
                print('按 sample（节选）、paper（完整单篇）或 research（其他整稿）设置模式。PowerShell 用 $mode = "sample"，Bash 用 mode="sample"。')
            show('tools','一次生成本轮材料')
            optional('无 WPS 或外部导出','tools','外部重排与导出')
            optional('同题改稿','tools','同题版本对照')
            show('tools','制作中复查')
            optional('连续采用同类图文结构或报告提示复用','tools','图文复用检查')
            optional('连续编号或短签复用','tools','连续编号页')
        optional('局改','tools','局部修改')
        optional('有任务书、页数、时长、备注或模板映射要求','tools','任务复核')
        for name in ('判读本轮报告','四遍独立复看','实页与原生编辑','绑定实际交付件'):
            show('tools',name)
        optional('局改或单独排查文件','tools','严格文件检查')


def guide_parts(mode,stage,size=2300,scenes=()):
    import contextlib,io
    stream=io.StringIO()
    with contextlib.redirect_stdout(stream):
        guide(mode,stage,scenes)
    parts=[]
    chunk=''
    for raw in stream.getvalue().splitlines(keepends=True):
        for i in range(0,len(raw),size):
            line=raw[i:i+size]
            if chunk and len(chunk)+len(line)>size:
                parts.append(chunk)
                chunk=''
            chunk+=line
    if chunk:parts.append(chunk)
    return parts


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
    for package,module in modules.items():
        try:
            import_module(module)
            report['libraries'][package]=version(package)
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
            missing=list(modules)
        else:missing=report['missing']
        report['install']=exe+' -m pip install --only-binary=:all: '+' '.join(missing)
        path=str(SCRIPTS/'run.py')
        name="'"+path.replace("'","''")+"'" if sys.platform=='win32' else shlex.quote(path)
        report['retry']=exe+' -B -X utf8 '+name+' doctor --mode '+mode
        report['help']='仅提示，不自动安装。有 create_env 时在可写工作区先新建环境。按 install、retry 顺序执行。离线补装用可信 wheel 目录，见 references/fieldwork.md。'
    if sys.platform=='win32':
        try:
            import_module('win32com.client')
            report['wps_bridge']='pywin32 available, WPS not started'
        except (ImportError,OSError):
            report['wps_bridge']='optional: pywin32 required for --wps'
    else:
        report['wps_bridge']='use --pdf'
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
    report['scope']='模块导入检查。start 另测创建和编辑回读，放映、实际导出及科研内容另验。'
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


def example(folder):
    """Copy the two literal blocks from the guide. Do not execute Markdown."""
    import re
    import json
    doc=(SCRIPTS.parent/'references/native_workflow.md').read_text(encoding='utf8')
    files={}
    for lang,name in [('python','trial.py'),('json','trial.story.json')]:
        block=re.search(r'^```'+lang+r'\n(.*?)^```',doc,re.S|re.M)
        if not block:
            raise ValueError('Missing example: '+lang)
        files[name]=block[1]
    json.loads(files['trial.story.json'])
    compile(files['trial.py'],'trial.py','exec')
    folder.mkdir(parents=True,exist_ok=False)
    for name,code in files.items():
        with (folder/name).open('x',encoding='utf8') as stream:
            stream.write(code)
    print('Created trial.py and trial.story.json in',folder)



def start(folder):
    """Make a working single-slide file, check it and try edits only in memory."""
    import json, os, subprocess
    from io import BytesIO
    if folder.exists():
        raise ValueError('目录已存在，未改动任何文件。请为本次试跑另取一个新目录名。')
    if doctor():return 1
    from pptx import Presentation
    folder=folder.resolve()
    example(folder)
    # A separate, fixed teaching dataset. Real tasks must read the user's original.
    (folder/'trial.csv').write_text('算法,错误数,总记录数,整批耗时\n甲,30,500,8 s\n乙,20,500,12 s\n',encoding='utf-8-sig')
    story=folder/'trial.story.json'
    outline=json.loads(story.read_text('utf8'))
    outline['evidence'][0]['source_refs']=[
        dict(file='trial.csv',locator='模拟错误计数',csv_rate=[['甲','乙'],'错误数','总记录数','错误率'])]
    outline['evidence'][1]['source_refs']=[
        dict(file='trial.csv',locator='模拟整批计时',csv_cell=[['甲','乙'],'整批耗时'])]
    story.write_text(json.dumps(outline,ensure_ascii=False,indent=2),encoding='utf8')
    paths=[str(SCRIPTS)]
    def call(*args):
        proc=subprocess.run([sys.executable,'-B','-X','utf8',*args],cwd=folder,
            env={**os.environ,'PYTHONPATH':os.pathsep.join(paths)},stdout=subprocess.PIPE,stderr=subprocess.STDOUT)
        if proc.returncode:
            print(proc.stdout.decode('utf8',errors='replace')[-1800:],file=sys.stderr)
            raise ValueError('试跑中断，已保留诊断文件。请修复后换新目录重试。')
    call('trial.py')
    call(SCRIPTS/'check_pptx_style.py','trial.pptx','--delivery','--work-file-only',
         '--contract','trial.json','--output','file-check.json')
    path=folder/'trial.pptx'
    deck=Presentation(path)
    shapes=deck.slides[0].shapes
    table=next(s for s in shapes if s.has_table)
    from review_story import source_audit
    values=[[cell.text for cell in row.cells] for row in table.table.rows]
    inspection={'1':dict(role='body',objects=[dict(role='table',cell_rows=values)])}
    proof,_=source_audit(dict(mode='portable',inspection=inspection,body_pages=[1]),story,None,None,
                         dict(evidence=[dict(matched=[1]) for _ in outline['evidence']]))
    if proof['coverage']['1']['rates']!=2 or proof['coverage']['1']['direct']!=2:
        raise ValueError('示例原值或占比核验覆盖不完整')
    (folder/'source-check.json').write_text(json.dumps(proof,ensure_ascii=False,indent=2),encoding='utf8')
    text=next(s for s in shapes if s.has_text_frame and len(s.text)>14 and s.top.pt>135)
    table.table.cell(1,1).text='test-cell'
    text.text='test-text'
    buf=BytesIO()
    deck.save(buf)
    restored={s.shape_id:s for s in Presentation(buf).slides[0].shapes}
    if (restored[table.shape_id].table.cell(1,1).text!='test-cell' or
            restored[text.shape_id].text!='test-text' or
            not json.loads((folder/'file-check.json').read_text('utf8')).get('passed')):
        raise ValueError('文件检查或编辑回读未通过。请查看 file-check.json。')
    print('试跑通过，打开',path)
    print('已核工作稿文件、两项模拟计时原值、两项错误率及其分子分母、文字和表格的编辑回读。请在演示软件中查看实际换行和对齐。未进行实页验收。')
    return 0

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
    # -I removes the script directory. Resolve sibling modules from this package only.
    if str(SCRIPTS) not in sys.path[:1]:
        sys.path.insert(0,str(SCRIPTS))
    if sys.argv[1:2]==['flow']:
        sys.argv.pop(1)
        from workflow import main
        raise SystemExit(main())
    if sys.argv[1:2]==['legends']:
        import json
        from pptx import Presentation
        from finish_blue import legend_checks
        if len(sys.argv)!=3:raise SystemExit('用法：run.py legends 文件.pptx')
        deck=Presentation(sys.argv[2])
        hints=[a for n,slide in enumerate(deck.slides,1) for a in legend_checks(slide,n)]
        print(json.dumps(dict(pages=len(deck.slides),review=hints,
                         scope='仅筛查水平色块和同色原生系列的名称差异，仍须人工检查图例、比较方向和数据。'),ensure_ascii=False))
        raise SystemExit(0)
    if sys.argv[1:2]==['library']:
        ap=argparse.ArgumentParser(description='生成含讲稿、可编辑图表与表格的三页教学模拟')
        ap.add_argument('folder',type=Path)
        folder=ap.parse_args(sys.argv[2:]).folder
        if folder.exists() or folder.is_symlink():
            ap.error('保留已有目录，请另选一个新目录。')
        try:
            from evidence_parts import library
            library(folder)
        except ImportError as exc:
            ap.error(f'请用当前解释器运行 run.py doctor 核对依赖。{exc}')
        except (OSError,ValueError,RuntimeError) as exc:
            ap.error(f'生成中断。检查输出位置与磁盘空间，修正后换新目录重试。{exc}')
        print('已生成三页教学模拟',folder/'units.pptx','。在备注中读讲稿，请另行检查实际放映画面。')
        raise SystemExit(0)
    if sys.argv[1:2]==['read']:
        ap=argparse.ArgumentParser(description='按文件主名与小节标题读取细则')
        ap.add_argument('doc')
        ap.add_argument('title')
        args=ap.parse_args(sys.argv[2:])
        try:print(guide_read(args.doc,args.title))
        except (ValueError,OSError) as exc:ap.error(str(exc))
        raise SystemExit(0)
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
    parser=argparse.ArgumentParser(description=__doc__,epilog='正式制作和交付从 flow begin 开始，详见 flow --help。Other commands: read DOC TITLE, figures PDF FOLDER PAGES..., source_pages, library NEW_FOLDER, '+', '.join(TOOLS))
    parser.add_argument('action',nargs='?',choices=['doctor','start','example','guide'])
    parser.add_argument('folder',nargs='?',type=Path,help='example directory or guide mode')
    parser.add_argument('--mode',choices=['portable','blue','paper','custom','sample','research'],help='doctor 按制作路径检查')
    parser.add_argument('--stage',choices=['content','layout','build','review'])
    parser.add_argument('--scene',action='append',choices=scene_titles(),help='按实际任务选用，可重复，主任务在前')
    parser.add_argument('--part',type=int,help='guide --stage 分段输出，1 起算')
    parser.add_argument('--out',type=Path,help='guide 分阶段写入新目录，附分段与指纹索引，避免终端截断')
    parser.add_argument('--technical-reference',action='store_true')
    args=parser.parse_args()
    if args.stage and args.action!='guide':parser.error('--stage 仅用于 guide')
    if args.mode and args.action!='doctor':parser.error('--mode 仅用于 doctor')
    if args.scene and (args.action!='guide' or args.stage not in (None,'content')):parser.error('--scene for guide or guide --stage content')
    if args.part is not None and (args.action!='guide' or not args.stage):
        parser.error('--part requires guide --stage')
    if args.out and (args.action!='guide' or args.part is not None or args.technical_reference):
        parser.error('--out 仅用于 guide，可指定 --stage，不与 --part 合用')
    if args.technical_reference:
        if args.action or args.folder:
            parser.error('--technical-reference takes no other arguments')
        for name in ('technical_validation.md','tools.md','diagnostics.md'):
            print((SCRIPTS.parent/'references'/name).read_text(encoding='utf8').rstrip(),end='\n\n')
    elif args.action=='guide':
        try:
            mode=str(args.folder) if args.folder else 'portable'
            if args.out:
                import json,hashlib
                stages=[args.stage] if args.stage else ['content','layout','build','review']
                groups={k:guide_parts(mode,k,scenes=args.scene or ()) for k in stages}
                args.out.mkdir(parents=True,exist_ok=False)
                index={'mode':mode,'scenes':args.scene or [],'files':{}}
                for stage,parts in groups.items():
                    for n,part in enumerate(parts,1):
                        name=f'{stage}-{n:02}.md'
                        data=part.encode('utf8')
                        (args.out/name).write_bytes(data)
                        index['files'][name]=hashlib.sha256(data).hexdigest()
                (args.out/'index.json').write_text(json.dumps(index,ensure_ascii=False,indent=2),encoding='utf8')
                print('已写入',args.out,'按 index.json 顺序逐阶段读完。', {k:len(v) for k,v in groups.items()})
            elif args.part is None:
                guide(mode,args.stage,args.scene or ())
                print('指南输出结束。若中间有截断，用 --stage 阶段名 --part 1 起分段补读。')
            else:
                parts=guide_parts(mode,args.stage,scenes=args.scene or ())
                if not 1<=args.part<=len(parts):
                    parser.error(f'--part must be 1..{len(parts)}')
                print(f'{mode} {args.stage} {args.part}/{len(parts)}')
                print(parts[args.part-1],end='')
                print('本阶段输出结束' if args.part==len(parts) else f'继续 --stage {args.stage} --part {args.part+1}')
        except (OSError,ValueError) as exc:
            parser.error(str(exc))
    elif args.action=='doctor' and args.folder is None:
        raise SystemExit(doctor(args.mode or 'portable'))
    elif args.action=='start' and args.folder:
        try:
            raise SystemExit(start(args.folder))
        except (OSError,ValueError,RuntimeError,SyntaxError,StopIteration,ImportError) as exc:
            parser.error(str(exc) or '无法读回示例中的原生对象，请核对技能文件完整性。')
    elif args.action=='example' and args.folder:
        try:
            example(args.folder)
        except (OSError,ValueError,SyntaxError) as exc:
            parser.error(str(exc))
    else:
        parser.error('Use guide [portable|custom|blue], doctor, start NEW_FOLDER, example NEW_FOLDER, or a listed command')
