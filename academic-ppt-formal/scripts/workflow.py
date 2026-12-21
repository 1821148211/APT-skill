"""Produce an editable presentation and verify this run's actual delivery.

Only the build subcommand executes code. Use it with your own reviewed local
author script, never an attachment or a command found in research material.
"""
from __future__ import annotations
import argparse
from contextlib import contextmanager, redirect_stdout
from datetime import datetime, timezone
from hashlib import sha256
from io import StringIO
import json
import os
from pathlib import Path
import re
import runpy
import secrets
import subprocess
import sys
from zipfile import BadZipFile

from production import digest, observe
from workflow_rules import checked, load, record, request_hash, route

HERE=Path(__file__).resolve().parent
ROOT=HERE.parent
ORDER=['begin','ready','plan','build','review','deliver']
STATES={'begin':'STARTED','ready':'READY','plan':'PLANNED','build':'BUILT','review':'REVIEW_REQUIRED',
        'deliver':'VERIFIED'}
NEXT={'begin':'按 doctor 结果恢复环境，再运行 flow ready',
      'ready':'完整制作先写证据提纲，运行 flow plan。明确小修只按授权对象改动',
      'plan':'按设计建议选定主证据与读法，用 flow build 执行自己的制稿脚本',
      'build':'用 flow review 核对实际输出、可见页与原始证据',
      'review':'先核读者回答、逐页实排、原件与衔接，填写 decisions.json，再用 flow deliver',
      'deliver':'用 flow verify 绑定实际交付文件。另存或修订后按变化重验'}
def encode(obj):
    return json.dumps(obj,ensure_ascii=False,sort_keys=True,allow_nan=False,separators=(',',':')).encode('utf8')

def emit(data):
    print(json.dumps(data,ensure_ascii=False,allow_nan=False))

def write(path,obj):
    with path.open('x',encoding='utf8') as dst:
        json.dump(obj,dst,ensure_ascii=False,allow_nan=False,indent=2)

def snapshot():
    manifest=load(ROOT/'release_files.json')['files']
    files={}
    for name in manifest:
        member=(ROOT/name).resolve()
        if not member.is_relative_to(ROOT):raise ValueError('本份 Skill 清单含超出目录的路径')
        files[name]=digest(member)
    return dict(name='academic-ppt-formal',root=str(ROOT),files=len(files),
                sha256=sha256(encode(files)).hexdigest())

def fresh(path,label):
    if path.exists() or path.is_symlink():
        raise ValueError(f'{label}已存在，请使用新名称并保留原件 {path}')

class Job:
    """Immutable numbered events. Replanning invalidates all later stages."""
    def __init__(self,path):
        self.path=path.resolve()
        self.events=self.path/'steps'
        self.live={}
        self.last=None
        self.index=0
        self.head=''
        self.ident=None
        if not self.events.is_dir():
            raise ValueError('NO_RUN 没有本次运行记录。只读说明或单独导出文件不能作为执行依据。请用 flow begin 开始')
        for file in sorted(self.events.glob('*.json')):
            obj=load(file)
            if (file.name!=f'{self.index+1:05d}.json' or obj.get('previous')!=self.head
                    or obj.get('index')!=self.index+1 or obj.get('action') not in ORDER
                    or obj.get('run')!=(self.ident or obj.get('run')) or not obj.get('run')):
                raise ValueError('执行链断开、缺项或混入其他任务 '+file.name)
            sig=obj.pop('digest',None)
            if sig!=sha256(encode(obj)).hexdigest():raise ValueError('执行记录变化 '+file.name)
            self._apply(obj,sig)
        if self.index and 'begin' not in self.live:
            raise ValueError('本轮未成功启动，查首个失败记录并换新工位')

    def _apply(self,obj,sig):
        self.index+=1
        self.head=sig
        self.last=obj
        self.ident=obj['run']
        i=ORDER.index(obj['action'])
        for name in ORDER[i:]:
            self.live.pop(name,None)
        if obj['ok']:
            self.live[obj['action']]=obj['data']

    def append(self,action,data,ok=True):
        e=dict(index=self.index+1,run=self.ident or secrets.token_hex(16),action=action,ok=ok,
               previous=self.head,utc=datetime.now(timezone.utc).isoformat(),data=data)
        sig=sha256(encode(e)).hexdigest()
        # A failure before the final rename leaves the last complete step intact.
        path=self.events/f'{self.index+1:05d}.json'
        tmp=self.events/(path.name+'.'+secrets.token_hex(4)+'.part')
        write(tmp,dict(e,digest=sig))
        fresh(path,'当前阶段')
        tmp.rename(path)
        self._apply(e,sig)

    def need(self,action):
        if action not in self.live:raise ValueError(f'本轮缺少有效的 {action} 阶段，请先完成或重跑这一阶段')
        return self.live[action]

    def fresh_path(self,name):
        return self.path/f'{self.index+1:05d}-{name}'

    @property
    def config(self):
        return self.need('begin')

    def verify_to(self,stage):
        c=self.config
        if snapshot()!=c['skill']:
            raise ValueError('当前 Skill 的目录或文件已变。请从原解包核验，改版须开新工位')
        if c.get('request_file'):
            checked(c['request_file'],'用户原话文件')
        for field in ('base','template','scope_file'):
            if c.get(field):checked(c[field],field)
        for item in c['sources']:checked(item,'研究材料')
        if stage=='begin':return
        ready=self.need('ready')
        for item in ready['files']:checked(item,'启动依据')
        if stage=='ready':return
        if not c['scope']:
            plan=self.need('plan')
            for name in ('story','task','design'):
                if plan.get(name):checked(plan[name],name)
            for item in plan['sources']:checked(item,'引用原件')
        if stage=='plan':return
        b=self.need('build')
        for name in ('builder','pptx','plan','contract'):
            if b.get(name):checked(b[name],name)
        for a in b['trace']['assets'].values():checked(a,'实际模板')
        for a in b.get('originals',[]):checked(a,'构图原图')
        if stage=='build':return
        review=self.need('review')
        for name in ('report','pptx','pdf','mapping','timing'):
            if review.get(name):checked(review[name],name)
        report=load(review['report']['path'])
        if report['mode']!=c['mode'] or bool(report.get('revision_scope'))!=bool(c['scope']):
            raise ValueError('审阅范围与启动任务不符')
        if not c['scope']:
            if (report.get('content_review',{}).get('status')!='MANUAL_REVIEW'
                or report['inputs'].get('story')!=self.need('plan')['story']
                or set(report['review_pages'])!=set(report['visible_pages'])):
                raise ValueError('完整制作必须按本轮证据提纲核对全部放映页')
        elif report['revision_scope']!=review.get('scope'):
            raise ValueError('实页复核未覆盖本次限定范围')
        if report['inputs'].get('plan')!=b['plan'] or report['pptx']!=review['pptx']['sha256'] or report['pdf']!=review['pdf']['sha256']:
            raise ValueError('页纲或审阅文件对不符')
        if stage=='review':return
        receipt=self.need('deliver')
        for name in ('closure','pptx','pdf','script'):
            if receipt.get(name):checked(receipt[name],'成品 '+name)
        if receipt['scope']!=('limited' if c['scope'] else 'full'):
            raise ValueError('交付范围与启动任务不符')

    def summary(self):
        stage=next((x for x in reversed(ORDER) if x in self.live),None)
        status=STATES[stage] if stage else 'NOT_STARTED'
        limit=bool(self.live.get('begin',{}).get('scope'))
        if not self.last or not self.last['ok']:status='PARTIAL'
        elif stage=='deliver' and limit:status='SCOPED_VERIFIED'
        result=dict(status=status,run=self.ident,scope='limited' if limit else 'full',steps=self.index,
                    last_completed=stage,record_sha256=self.head,job=str(self.path),next=NEXT.get(stage,'核对原始指令'))
        if self.last and not self.last['ok']:result.update(failure=self.last['data'])
        if stage=='ready' and limit:result['next']='按已登记对象用 flow build 执行自带模板的小修脚本'
        if stage=='deliver':
            result['delivery']={k:v for k,v in self.live['deliver'].items() if k in ('pptx','pdf','script','editor','reader','receipt')}
            result['limit']='已核执行、文件指纹和复核记录。论证、读者身份及实际放映需另说明。'
        return result

@contextmanager
def exclusive(job):
    lock=job.path/'running.lock'
    try:
        handle=lock.open('x',encoding='ascii')
    except FileExistsError:
        raise ValueError('此任务正在执行。意外中止后，先核实 running.lock 中的进程已退出，再将该锁移到备份位置') from None
    try:
        with handle:handle.write(str(os.getpid()))
        yield
    finally:lock.unlink(missing_ok=True)

def begin(job,a):
    request=(a.request_file.read_text('utf-8-sig') if a.request_file else a.request).strip()
    if not request:raise ValueError('需要本次任务的完整用户原话')
    mode,scope=route(a,request)
    if a.ticket and not re.fullmatch('[a-zA-Z0-9_.-]{8,100}',a.ticket):
        raise ValueError('任务编号必须为 8 至 100 个英文字母、数字、点、横线或下划线')
    template=a.template or a.base
    data=dict(skill=snapshot(),request=request,request_sha256=request_hash(request),
        request_file=record(a.request_file) if a.request_file else None,mode=mode,scenes=a.scene,
        base=record(a.base,'原稿') if a.base else None,template=record(template,'模板') if template else None,
        scope=scope,scope_file=record(a.scope) if a.scope else None,ticket=a.ticket,
        script_requested=a.script,
        sources=[record(p,'研究材料') for p in a.source])
    job.append('begin',data)

def ready(job,a):
    import run
    from workflow_rules import overview
    job.verify_to('begin')
    config=job.config
    mode=config['mode']
    guide='custom' if mode=='custom' else 'portable' if mode=='portable' else 'blue'
    diagnostic=StringIO()
    with redirect_stdout(diagnostic):
        error=run.doctor(mode)
    diagnostic=json.loads(diagnostic.getvalue())
    folder=job.fresh_path('guide')
    folder.mkdir()
    write(folder/'doctor.json',diagnostic)
    if error:
        emit(diagnostic)
        raise ValueError('依赖或指定资产没有就绪。保留当前工位，补齐后重试 flow ready。详见 '+str(folder/'doctor.json'))
    if config.get('template'):
        info=overview(config['template'],config['scope'])
        write(folder/'template.json',info)
    guide_files={}
    for stage in (('build','review') if config['scope'] else ('content','layout','build','review')):
        for i,part in enumerate(run.guide_parts(guide,stage,scenes=config['scenes']),1):
            path=folder/f'{stage}-{i:02}.md'
            path.write_bytes(part.encode('utf8'))
            guide_files[path.name]=digest(path)
    write(folder/'index.json',dict(mode=guide,scenes=config['scenes'],files=guide_files))
    job.append('ready',dict(files=[record(p) for p in sorted(folder.iterdir())],folder=str(folder)))
    print('已核制作环境。按阶段查看',folder/'index.json','。生成指南不代表已经阅读。')
    if config.get('template'):print('模板画幅、版式和对象编号',folder/'template.json')

def plan(job,a):
    from review_story import require_story,expand_refs
    from finish_blue import task_spec
    job.verify_to('ready')
    c=job.config
    if c['scope']:raise ValueError('当前为用户明确限定的小修。请按原话直接处理指定对象，不得擅自扩为重排')
    outline=load(a.story)
    entries=require_story(outline)
    if not any(e.get('ask') for e in entries):
        raise ValueError('提纲至少给一个具体追问 ask，以正文 facts、表格 cells 或图表 points 回答，便于初读者判断')
    refs={}
    for item in entries:
        for ref in expand_refs(item.get('source_refs',[])):
            file=record(a.story.parent/ref['file'],'提纲引用原件')
            refs[file['path']]=file
    if outline.get('source_refs'):raise ValueError('请把 source_refs 登记在具体 evidence 项内')
    if c['sources'] and not refs:
        raise ValueError('启动时登记了研究材料，须在对应提纲项中给出 source_refs')
    if c['sources'] and not set(x['sha256'] for x in c['sources']) & set(x['sha256'] for x in refs.values()):
        raise ValueError('提纲未引用任何已登记研究材料。核对实际文件和来源')
    task=a.task
    if task:
        spec=task_spec(task)
        if spec['scene'] not in c['scenes'] or spec.get('mode',c['mode'])!=c['mode']:
            raise ValueError('任务场景或模板与本次启动不符')
        if spec.get('template') and spec['template']['sha256']!=(c['template'] or {}).get('sha256'):
            raise ValueError('任务要求的模板与实际启动原件不符')
    data=dict(story=record(a.story),task=record(task) if task else None,sources=list(refs.values()),evidence=len(entries))
    text=invoke(['design','--story',a.story.resolve(),'--brief'],capture=True)
    proof=job.fresh_path('design.txt')
    proof.write_bytes(text.encode('utf8'))
    data['design']=record(proof)
    checked(data['story'],'证据提纲')
    job.append('plan',data)
    print(text.rstrip())
    print('已保存本轮构图依据',proof)

def invoke(argv,*,allow=(0,),capture=False):
    proc=subprocess.run([sys.executable,'-B','-I','-X','utf8',str(HERE/'run.py'),*map(str,argv)],
                        capture_output=True,encoding='utf8',errors='replace')
    if proc.returncode not in allow:
        raise ValueError(f'{argv[0]} 退出 {proc.returncode}。'+(proc.stderr or proc.stdout or '未返回原因').strip()[-3200:])
    if proc.stderr.strip():print(proc.stderr.rstrip(),file=sys.stderr)
    if not capture and proc.stdout.strip():print(proc.stdout.rstrip())
    return proc.stdout

def build(job,a):
    job.verify_to('plan')
    config=job.config
    path=a.output.resolve()
    if a.output.is_symlink() or path.suffix.lower()!='.pptx':
        raise ValueError('成稿需用可写目录下新的 .pptx 文件名')
    for p in [path,path.with_suffix('.plan.json')]+([] if config['mode']=='custom' else [path.with_suffix('.json')]):
        fresh(p,'工作文件')
    if path.is_relative_to(ROOT):raise ValueError('请在技能包外的独立目录制作')
    if a.builder.suffix.lower()!='.py':raise ValueError('请指定本次自行编写、核查过的 Python 制稿脚本')
    builder=record(a.builder,'本地制作脚本')
    user_args=list(a.args or [])
    old_argv=sys.argv
    old_path=list(sys.path)
    old_cwd=Path.cwd()
    script=Path(builder['path'])
    supplied={x['path'] for x in config['sources']}
    if script.is_relative_to(ROOT) or str(script) in supplied:
        raise ValueError('只执行本次自行编写的本地脚本。请勿运行附件、原件或包内工具作为制稿脚本')
    story=None if config['scope'] else checked(job.need('plan')['story'])
    from production import observe
    with observe(path) as trace:
        try:
            sys.path[:]=[str(HERE),str(script.parent),*old_path]
            sys.argv=[str(script),*user_args]
            try:runpy.run_path(str(script),run_name='__main__')
            except SystemExit as ex:
                if ex.code not in (None,0):raise ValueError(f'制作脚本退出 {ex.code}') from ex
        finally:
            os.chdir(old_cwd)
            sys.argv=old_argv
            sys.path[:]=old_path
        checked(builder,'制作脚本')
        proof=trace.collect(config['mode'],config['template'],story,config['scope'])
    job.verify_to('plan')
    plan_path=path.with_suffix('.plan.json')
    specs=load(plan_path)
    sheets=specs.values() if isinstance(specs,dict) else specs
    originals={str((plan_path.parent/p).resolve()) for sheet in sheets for p in sheet.get('originals',[])}
    rec=dict(builder=builder,pptx=record(path),plan=record(plan_path),trace=proof,
             originals=[record(p,'原图') for p in sorted(originals)])
    if config['mode']!='custom':
        rec['contract']=record(path.with_suffix('.json'),'原生对象合同')
        contract=load(rec['contract']['path'])
        expected=('portable' if contract['template'].get('family')=='portable' else 'sample' if contract['mode']=='sample'
                  else 'paper' if contract.get('scenario')=='single_paper' else 'research')
        if expected!=config['mode']:raise ValueError('实际稿件模式与本次启动不符')
    if config.get('scope'):
        from workflow_rules import local_diff
        rec['trace']['changed']=local_diff(checked(config['base']),path,config['scope'])
    if config['mode']!='custom' and not config['scope']:
        from series_check import audit
        rec['chart_audit']=audit(path)
        for chart,result in rec['chart_audit']:
            if isinstance(result,int) and result>0:
                print(f'图表缓存核对通过 {Path(chart).name} 已核对 {result} 个值')
            else:
                print(f'图表引用待人工核实 {Path(chart).name} {result}')
    job.append('build',rec)
    if config['scope']:print('已按原件逐一比对。限定范围内实际变动的对象',proof['changed'])
    else:print('已实作',proof['origin'],'。正文页数',len(proof['components']),'。登记对象数',sum(map(len,proof['components'].values())))

def review(job,a):
    from workflow_rules import template_proof
    job.verify_to('build')
    c=job.config
    b=job.need('build')
    mode=c['mode']
    base=checked(b['pptx'])
    out=a.folder.resolve()
    fresh(out,'复核目录')
    if a.folder.is_symlink() or out.is_relative_to(ROOT):raise ValueError('复核请在技能包外新建目录')
    task_item=job.live.get('plan',{}).get('task')
    task=checked(task_item) if task_item else None
    proof=template_proof(c,base,b['trace'],load(task) if task else None,a.mapping)
    draft=base
    if a.pptx or a.geometry:
        if mode=='custom' or a.wps or not (a.pptx and a.geometry):
            raise ValueError('外部原生重排须同时绑定 --pptx 实测稿、--geometry 依据和 --pdf 同版导出')
        if load(a.geometry).get('source_sha256')!=b['pptx']['sha256']:
            raise ValueError('外部重排的输入与本次实作的源稿不符')
        draft=a.pptx.resolve()
    cmd=['finish_blue',draft,out,'--mode',mode,'--plan',b['plan']['path'],'--edit-test']
    if mode!='custom':
        cmd.extend(['--contract',b['contract']['path']])
    if task:cmd.extend(['--task',task])
    scope=None
    if c['scope']:
        scope={k:v['change'] for k,v in c['scope']['pages'].items()}
        scope_file=job.fresh_path('scope.json')
        write(scope_file,scope)
        cmd.extend(['--scope',scope_file])
    else:cmd.extend(['--story',job.need('plan')['story']['path']])
    if a.mapping and not c.get('base'):raise ValueError('页映射用于有原稿的修订')
    if a.wps and mode=='custom':
        from textbox_geometry import open_wps
        pdf=job.fresh_path('export.pdf')
        fresh(pdf,'导出文件')
        with open_wps(draft) as (_,live):
            live.SaveAs(str(pdf),32)
        cmd.extend(['--pdf',pdf])
    elif a.wps:
        cmd.append('--wps')
    else:
        if not a.pdf:raise ValueError('请给 --wps 或提供真实导出的 --pdf')
        if mode!='custom' and not a.geometry:
            raise ValueError('原生稿缺实际重排记录，按外部重排说明补 --geometry 和 --pptx。仅有 PDF 可用 finish_blue 预检，不能交付为已验')
        cmd.extend(['--pdf',a.pdf.resolve()])
        if a.geometry:cmd.extend(['--geometry',a.geometry.resolve()])
    if a.reference:cmd.extend(['--reference',a.reference.resolve()])
    if a.approved_reference:cmd.extend(['--approved-reference',a.approved_reference.resolve()])
    invoke(cmd,allow=(3,))
    job.verify_to('build')
    rep=load(out/'review.json')
    if rep['status']!='REVIEW_REQUIRED' or rep['blocks'] or rep['pending']:
        raise ValueError('仍有未验项或封面待填，只能保留为工作稿。查看 '+str(out/'review.json'))
    if rep['edit_roundtrip']['status']!='READ_BACK':
        raise ValueError('没有读回可编辑对象，不能作为可编辑成稿交付')
    if not c['scope'] and (rep['content_review']['status']!='MANUAL_REVIEW'
            or set(rep['body_pages'])!={int(k) for k in b['trace']['components']}):
        raise ValueError('提纲核对或正文范围不符，只能作为工作稿')
    if not c['scope'] and not rep.get('first_look'):
        raise ValueError('未形成主体初读题。请在证据提纲中绑定至少一个具体 ask 及对应证据，重新排版核验')
    reviewed=rep['reviewed_files']
    newppt=Path(reviewed['pptx'])
    newpdf=Path(reviewed['pdf'])
    if (mode=='custom' or not a.wps) and newppt.resolve()!=draft.resolve():
        raise ValueError('复核稿与实际输入不符')
    if rep['inputs'].get('task')!=task_item:
        raise ValueError('任务约定有变化。同名 task.json 应在 flow plan 时用 --task 登记')
    import rehearse
    timing=rehearse.evaluate(newppt,pdf=newpdf,task=task if task and 'budget' in load(task) else None)
    timefile=job.fresh_path('rehearsal.json')
    write(timefile,timing)
    readback=None
    if not c['scope']:
        from visual_review import inspect as inspect_visuals
        try:
            readback=record(inspect_visuals(job,out,rep,newppt,newpdf))
        except (OSError,ValueError,KeyError,TypeError,IndexError,AttributeError,RuntimeError) as exc:
            print('附加视觉对读未完成，按同宽原页人工复查。',exc,file=sys.stderr)
    job.append('review',dict(readback=readback,report=record(out/'review.json'),pptx=record(newppt),pdf=record(newpdf),
        timing=record(timefile),renderer='WPS' if a.wps else 'external_supplied',scope=scope,
        template_proof=proof,mapping=record(a.mapping) if a.mapping else None))
    print('检查目录',out,'。请对照原件看完全部实页，再核对初读与决策记录。')
    print('讲稿估读',timing['estimated_seconds'],'秒，数字展开',timing['spoken_estimate']['seconds'],'秒。尚未实讲。详见',timefile)

def _closure(job,*,verify=True,pptx=None,pdf=None):
    from close_review import close,validate_notes
    r=job.need('review')
    folder=checked(r['report'],'审阅记录').parent
    result=close(folder,pptx or checked(r['pptx']),pdf or checked(r['pdf']),verify=verify)
    if verify:validate_notes(load(folder/'review.json'),load(folder/'decisions.json'))
    wanted='SCOPED_REVIEW_RECORDED' if job.config['scope'] else (
        'CUSTOM_REVIEW_RECORDED' if job.config['mode']=='custom' else 'REVIEW_RECORDED')
    if result.get('status')!=wanted:raise ValueError('不能将局部或待填稿登记为已核完整成稿')
    return result

def _speech(job):
    from rehearse import script_text
    r=job.need('review')
    data=load(checked(r['timing']))
    if data['deck_sha256']!=r['pptx']['sha256'] or data['pdf_sha256']!=r['pdf']['sha256']:
        raise ValueError('讲稿与最终演示稿或 PDF 不同版')
    return script_text(data).encode('utf8')

def deliver(job,a):
    """Copy only the closure-bound pair. All private records stay in the job."""
    from tempfile import TemporaryDirectory
    import shutil
    job.verify_to('review')
    r=job.need('review')
    dest=a.destination.resolve()
    fresh(dest,'交付目录')
    if a.destination.is_symlink() or dest.is_relative_to(ROOT) or dest.is_relative_to(job.events):
        raise ValueError('交付目录请放在步骤日志和 Skill 之外')
    closure=Path(r['report']['path']).parent/'closure.json'
    result=_closure(job,verify=closure.exists())
    source={key:checked(r[key]) for key in ('pptx','pdf')}
    script=_speech(job) if a.script or job.config.get('script_requested') else None
    if script:
        from pptx import Presentation
        deck=Presentation(source['pptx'])
        visible=load(r['report']['path'])['visible_pages']
        missing=[n for n in visible if not deck.slides[n-1].has_notes_slide
                 or not getattr(deck.slides[n-1].notes_slide.notes_text_frame,'text','').strip()]
        if missing:raise ValueError(f'逐页讲稿缺第 {missing} 页备注，不能把空稿标作完整讲稿')
    dest.parent.mkdir(parents=True,exist_ok=True)
    with TemporaryDirectory(prefix='.reviewed-',dir=dest.parent) as tmp:
        stage=Path(tmp)/'pair'
        stage.mkdir()
        targets={k:stage/(dest.name+'.'+k) for k in source}
        for k,path in targets.items():
            shutil.copyfile(source[k],path)
            if digest(path)!=result[k]:raise ValueError('交付前后文件不符，请重验')
        if script:
            (stage/'逐页讲稿.md').write_bytes(script)
        _closure(job,pptx=targets['pptx'],pdf=targets['pdf'])
        fresh(dest,'交付目录')
        stage.rename(dest)
    delivered={k:record(dest/path.name) for k,path in targets.items()}
    for k in ('pptx','pdf'):
        if delivered[k]['sha256']!=r[k]['sha256']:raise ValueError('交付副本发生变化，请用新目录复核')
    if script:
        delivered['script']=record(dest/'逐页讲稿.md')
        if delivered['script']['sha256']!=sha256(script).hexdigest():raise ValueError('讲稿交付失败，另选新目录复核')
    job.append('deliver',dict(**delivered,closure=record(closure),scope='limited' if job.config['scope'] else 'full',
              editor=result.get('edit_roundtrip',{}).get('status','NOT_TESTED'),
              reader=result.get('reader_mode'),receipt=f'steps/{job.index+1:05d}.json'))
    verify(job,None)

def verify(job,a):
    job.verify_to('deliver')
    receipt=job.need('deliver')
    c=job.config
    paths={}
    if a:
        if a.ticket and a.ticket!=c.get('ticket'):raise ValueError('当前宿主任务编号不符')
        if a.request_file and request_hash(a.request_file.read_text('utf-8-sig'))!=c['request_sha256']:
            raise ValueError('本次用户原话与制作任务不符')
        if a.request_sha256 and a.request_sha256!=c['request_sha256']:raise ValueError('本次用户指令指纹不符')
        if a.expect and a.expect!=receipt['scope']:raise ValueError('本次验收范围与要求不符')
        if bool(a.pptx)!=bool(a.pdf):raise ValueError('指定交付件时需同时给出 --pptx 和 --pdf')
        if a.script and not receipt.get('script'):raise ValueError('该次没有交付讲稿，不能验证')
    for key in ('pptx','pdf','script'):
        if key not in receipt:continue
        supplied=getattr(a,key,None) if a else None
        path=supplied or Path(receipt[key]['path'])
        if path.suffix.lower()!=('.md' if key=='script' else '.'+key) or digest(path)!=receipt[key]['sha256']:
            raise ValueError(key+' 与本轮已核交付文件不符')
        paths[key]=path
    if c.get('script_requested') and 'script' not in paths:raise ValueError('用户要求的逐页讲稿缺失')
    if 'script' in paths and paths['script'].read_bytes()!=_speech(job):
        raise ValueError('逐页讲稿与本轮放映备注不同步')
    _closure(job,pptx=paths['pptx'],pdf=paths['pdf'])

def parser():
    from run import scene_titles
    top=argparse.ArgumentParser(description='丰富版真实执行。从 begin 开始，按证据和实际产物复核；仅 status 和 verify 不写记录。')
    sub=top.add_subparsers(dest='action',required=True)
    def make(name,hint):
        p=sub.add_parser(name,help=hint,description=hint)
        p.add_argument('job',type=Path,help='本次工作记录目录')
        return p
    p=make('begin','原样绑定用户要求、模板和执行路径，检查依赖并备好阶段指南')
    src=p.add_mutually_exclusive_group(required=True)
    src.add_argument('--request',help='完整用户指令')
    src.add_argument('--request-file',type=Path,help='含原始指令的 UTF-8 文本')
    p.add_argument('--scene',choices=list(scene_titles()),required=True,action='append')
    p.add_argument('--mode',choices=['portable','custom','research','paper','sample'])
    p.add_argument('--template',type=Path,help='指定原件 .pptx 或 .potx')
    p.add_argument('--base',type=Path,help='要优化的原稿 .pptx')
    p.add_argument('--source',action='append',type=Path,default=[],help='本次研究材料，可重复')
    p.add_argument('--scope',type=Path,help='仅用户明示的小修。提供原话、页和对象编号')
    p.add_argument('--ticket',help='可选，来自宿主的本轮任务编号')
    p.add_argument('--script',action='store_true',help='用户要求逐页讲稿，交付时同时生成并核对')
    make('ready','依赖补齐后重新检查本轮原件及制作环境')
    p=make('plan','登记原始证据提纲并实际执行构图设计。更新后重新制作')
    p.add_argument('story',type=Path)
    p.add_argument('--task',type=Path,help='页数、时长、讲稿等任务约定')
    p=make('build','以当前 Skill 的原生 API 运行本次自行编写的制稿脚本，绑定实际输出')
    p.add_argument('builder',type=Path)
    p.add_argument('output',type=Path,help='脚本实际另存的 PPTX 文件名')
    p.add_argument('--wps',type=Path,metavar='检查目录',help='成功后直接用 WPS 进入本轮审阅')
    p.add_argument('--mapping',type=Path)
    p.add_argument('--args',nargs=argparse.REMAINDER,help='仅传给制稿脚本的参数，放在最后')
    p=make('review','实排与审阅。退出 3 需要人工复核，仍未完成交付')
    p.add_argument('folder',type=Path)
    src=p.add_mutually_exclusive_group(required=True)
    src.add_argument('--wps',action='store_true')
    src.add_argument('--pdf',type=Path)
    for name in ('geometry','pptx','mapping','reference','approved-reference'):
        p.add_argument('--'+name,type=Path)
    p=make('deliver','对本轮人工复核记录结案，并另存、核对实际交付件')
    p.add_argument('destination',type=Path)
    p.add_argument('--script',action='store_true',help='一并导出所有放映页的备注为逐页讲稿')
    p=make('verify','只读复验实际交付件、本轮执行链及用户限定的范围')
    for name in ('pptx','pdf','script','request-file'):p.add_argument('--'+name,type=Path)
    p.add_argument('--request-sha256')
    p.add_argument('--ticket')
    p.add_argument('--expect',choices=('full','limited'))
    make('status','显示本轮已实作的步骤和下一步。已交付则重新核验文件')
    return top

def main():
    a=parser().parse_args()
    action=a.action
    job=None
    writable=action not in ('status','verify')
    try:
        if action=='begin':
            if a.job.resolve().is_relative_to(ROOT):
                raise ValueError('请在技能目录外使用一个新的工作目录')
            fresh(a.job,'工作记录目录')
            a.job.mkdir(parents=True)
            (a.job/'steps').mkdir()
        job=Job(a.job)
        if not writable:
            if (job.path/'running.lock').exists():raise ValueError('当前阶段尚在写入，请完成后复核')
            if action=='verify' or 'deliver' in job.live:
                verify(job,a if action=='verify' else None)
            elif job.live:
                job.verify_to(next(k for k in reversed(ORDER) if k in job.live))
            emit(job.summary())
            return 0 if job.last and job.last['ok'] else 2
        with exclusive(job):
            job=Job(a.job)
            try:
                if action=='begin':
                    begin(job,a)
                    action='ready'
                if action=='build':
                    build(job,a)
                    if a.wps:
                        action='review'
                        a=argparse.Namespace(folder=a.wps,wps=True,mapping=a.mapping,pdf=None,
                                             pptx=None,geometry=None,reference=None,approved_reference=None)
                if action!='build':
                    {'ready':ready,'plan':plan,'review':review,'deliver':deliver}[action](job,a)
            except Exception as exc:
                # Never silently fall back to another mode or reuse an older success.
                remedy={'begin':'核原话、授权范围和指定原件，新建工作记录。不要自行改用其他模板',
                        'ready':'核诊断记录，补齐对应依赖或原件后重试 flow ready',
                        'plan':'回到证据原件和提纲，修复后重试 flow plan',
                        'build':'核对制作脚本与本轮原件，保留已输出文件，用新文件名重试 flow build',
                        'review':'核实本次导出及错误，实质改稿从 plan 或 build 重做，单独重验换新检查目录',
                        'deliver':'查看本轮复核记录及实际成品，缺项补齐后重试 flow deliver，改稿后须重新核验'}[action]
                failure_data=dict(error=type(exc).__name__,detail=str(exc)[:4800],remedy=remedy)
                if action=='deliver' and type(exc).__name__=='ReviewIssues':
                    failure_data['issues']=exc.issues
                    failure_data['remedy']=f"完整清单见 steps/{job.index+1:05d}.json 的 data.issues。"+remedy
                job.append(action,failure_data,ok=False)
                raise
        emit(job.summary())
        return 3 if action=='review' else 0
    except Exception as exc:
        status='NOT_VERIFIED' if not writable else 'PARTIAL'
        if str(exc).startswith('NO_RUN'):status='NO_RUN'
        failure=dict(status=status,action=action,error=type(exc).__name__,detail=str(exc)[:4800])
        if job is not None:
            failure['job']=str(job.path)
            failure['run']=job.ident
            if job.last and not job.last['ok']:
                failure['next']=job.last['data'].get('remedy')
        if action=='build' and exc.__traceback__:
            import traceback
            for frame in traceback.extract_tb(exc.__traceback__):
                if Path(frame.filename).resolve()==a.builder.resolve():
                    failure['location']=f'{frame.filename} 第 {frame.lineno} 行'
        emit(failure)
        return 2

if __name__=='__main__':
    raise SystemExit(main())
