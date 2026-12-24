"""Page the installed guides without elision. Keep progress in the working folder."""
import json,sys,secrets,hashlib
from pathlib import Path

ROOT=Path(__file__).resolve().parents[1]
GUIDES=('content_structure','decisions','authoring','layout_choices','native_workflow','research','peer')
def portions():
    pages=[]
    for name in GUIDES:
        body=(ROOT/'references'/(name+'.md')).read_text('utf8')
        start=0
        while start<len(body):
            end=min(start+3600,len(body))
            if end<len(body):
                cut=body.rfind('\n',start,end)
                if cut>=start+1000:end=cut+1
            pages.append((name,start,body[start:end]))
            start=end
    return pages

def signature(pages):
    raw=json.dumps([str(ROOT),(ROOT/'SKILL.md').read_text('utf8'),pages],ensure_ascii=False).encode()
    return hashlib.sha256(raw).hexdigest()

def progress(folder):
    pages=portions()
    f=Path(folder)/'skill-reading.json'
    sig=signature(pages)
    info=json.loads(f.read_text('utf8')) if f.is_file() else {}
    workspace=str(f.parent.resolve())
    if info.get('source')!=sig or info.get('workspace')!=workspace:
        info=dict(source=sig,workspace=workspace,done=0)
    return f,pages,info

def require(folder):
    f,pages,info=progress(folder)
    if info['done']!=len(pages):
        raise ValueError(f'整稿规则未读完（{info["done"]}/{len(pages)}）。运行 python -B -X utf8 "{Path(__file__).resolve()}" "{f.parent}" 接续，按末尾提示逐段读。')
    return info['source']

def show(folder,confirm=None):
    f,pages,info=progress(folder)
    if confirm:
        if confirm!=info.get('pending'):raise ValueError('确认码不对应当前段。无参数码重显当前段。')
        info['done']+=1
        del info['pending']
    n=info['done']
    if n<len(pages):
        name,start,body=pages[n]
        info.setdefault('pending',secrets.token_hex(4))
        print(f'[{n+1}/{len(pages)}] {name}.md 字符偏移 {start}')
        print(body,flush=True)
        print('本段结束。确认全文可见后，同一命令最后只带本段码',info['pending'],'继续。若截断，去掉码重显，增加输出预算。')
    else:print('整稿必读文件已逐段确认。逐页按实际职责使用 studio.labels，复审按 peer.md 执行。')
    f.parent.mkdir(exist_ok=True,parents=True)
    tmp=f.with_suffix('.tmp')
    tmp.write_text(json.dumps(info,indent=2),'utf8')
    tmp.replace(f)

if __name__=='__main__':show(*sys.argv[1:])
