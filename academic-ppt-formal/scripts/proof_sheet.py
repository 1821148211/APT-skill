"""Optional, local-only proof sheet. Never edits the presentation or evaluates claims."""
import argparse
import base64
import difflib
import hashlib
from html import escape
import json
from pathlib import Path
import re
from zipfile import BadZipFile

STYLE = """
body{margin:0 auto;padding:1.6em 3vw;max-width:1700px;background:#edf3f6;color:#183448;font:16px/1.7 'Microsoft YaHei',sans-serif}
a,summary{color:#075e75}summary{cursor:pointer}nav{display:flex;flex-wrap:wrap;gap:14px}
h1{font-size:24px}h2{font-size:19px;margin:.45em 0}small{color:#496376}
section{border-top:2px solid #164d67;padding:15px 0;margin:28px 0;break-inside:avoid}
.grid{display:grid;grid-template-columns:1.55fr 1fr;gap:2vw}img{width:100%;height:auto;display:block}
.oral{white-space:pre-wrap;overflow-wrap:anywhere}mark{background:#ffebac;color:inherit}details{margin:.4em 0}
pre{white-space:pre-wrap;overflow-wrap:anywhere;background:white;padding:1em}summary{font-weight:600}
@media(max-width:920px){.grid{display:block}body{font-size:15px}nav{gap:9px}}
"""

def changes(old,new):
    """Mark additions in spoken order, without guessing their meaning."""
    if old is None or old==new:return escape(new)
    def split(s):
        return re.split(r'(?<=[。！？!?；\n])',s)
    a,b=split(old),split(new)
    chunks=[]
    for tag,_,_,x,y in difflib.SequenceMatcher(None,a,b,autojunk=False).get_opcodes():
        value=escape(''.join(b[x:y]))
        if value:chunks.append(value if tag=='equal' else '<mark>'+value+'</mark>')
    return ''.join(chunks)

def read_deck(path):
    from pptx import Presentation
    deck=Presentation(path)
    result=[]
    for i,slide in enumerate(deck.slides,1):
        if slide._element.get('show','1').lower() in ('0','false','off'):continue
        frame=slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
        result.append((i,frame.text.strip() if frame is not None else ''))
    return result,len(deck.slides)

def pic(pg):
    box=pg.rect
    z=min(1600/box.width,2000/box.height)
    raw=pg.get_pixmap(matrix=pdf.Matrix(z,z),alpha=False,colorspace=pdf.csRGB).tobytes('png')
    return 'data:image/png;base64,'+base64.b64encode(raw).decode('ascii')

def source_panels(sources):
    for path in sources:
        title=escape(path.name)
        if path.suffix.lower()=='.pdf':
            with pdf.open(path) as doc:
                if doc.needs_pass:raise ValueError('原件已加密')
                for i,pg in enumerate(doc):
                    if i>=30:break
                    yield f'<details><summary>{title} · 原件第 {i+1} 页</summary><img loading="lazy" alt="原文" src="{pic(pg)}"></details>'
                if len(doc)>30:yield '<p>仅列出原件前 30 页，后续请回原 PDF。</p>'
        elif path.suffix.lower() in ('.csv','.tsv','.txt','.md'):
            with path.open(encoding='utf-8-sig') as f:data=f.read(50001)
            suffix='（仅前 50000 字符）' if len(data)>50000 else ''
            text='\n'.join(f'{i:>4}  {line}' for i,line in enumerate(data[:50000].splitlines(),1))
            yield f'<details><summary>{title}{suffix}</summary><pre>{escape(text)}</pre></details>'
        else:raise ValueError('原件支持 PDF 或 UTF-8 CSV、TSV、TXT、MD')

def write_sheet(a):
    slides,total=read_deck(a.pptx)
    prior=read_deck(a.previous)[0] if a.previous else []
    if not slides:raise ValueError('没有可见页')
    if prior and len(prior)!=len(slides):raise ValueError('页数已变，请去掉 --previous，按主题人工对读')
    if a.output.suffix.lower()!='.html':raise ValueError('请指定新 .html 文件')
    if a.output.exists():raise ValueError('输出已存在，请使用新名称')
    page_id=hashlib.sha256(a.pptx.read_bytes()).hexdigest()
    pdf_id=hashlib.sha256(a.pdf.read_bytes()).hexdigest()
    lines=['<!doctype html><html lang="zh-CN"><meta charset=utf-8>',
        """<meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src data:; style-src 'unsafe-inline'">""",
        '<meta name="viewport" content="width=device-width,initial-scale=1">',
        '<title>实页与讲稿对读</title><style>'+STYLE+'</style><body id="top">',
        '<h1>实页与讲稿对读</h1><small>内部校读件，含备注和所选原件。仅按放映顺序对齐，页数相同不能证明同版。请先核对主题与页序。</small>',
        '<p>放映画面能否读出结论的依据？把备注里的代词换成组名，再读前后两句。</p>']
    if prior:lines.append('<p>黄色为新增或改写句。展开原备注可查删去的限定。换序或拆页时请人工配对。</p>')
    lines.append('<nav>'+''.join(f'<a href="#p{i}">{i:02}</a>' for i in range(1,len(slides)+1))+('<a href="#source">原件</a>' if a.source else '')+'</nav>')
    with pdf.open(a.pdf) as doc:
        if doc.needs_pass or len(doc) not in (total,len(slides)):raise ValueError('PDF 加密或页数与演示稿不对应')
        for i,(physical,text) in enumerate(slides,1):
            k=physical if len(doc)==total else i
            old=prior[i-1][1] if prior else None
            lines.append(f'<section id="p{i}"><h2>放映 {i:02}　<small>演示稿第 {physical} 页　PDF 第 {k} 页</small></h2>')
            lines.append(f'<div class="grid"><div><img alt="实页 {i}" loading="lazy" src="{pic(doc[k-1])}"></div><div>')
            lines.append('<div class="oral">'+(changes(old,text) if text else '本页无备注')+'</div>')
            if old is not None and old!=text:
                lines.append('<details><summary>上版备注</summary><div class="oral">'+escape(old or '无备注')+'</div></details>')
            lines.append('</div></div><a href="#top">目录</a></section>')
    if a.source:
        lines.append('<h2 id="source">回查所选原件</h2>')
        lines.extend(source_panels(a.source))
        lines.append('<a href="#top">目录</a>')
    lines.append('</body></html>')
    with a.output.open('x',encoding='utf8') as f:f.write('\n'.join(lines))
    print(json.dumps(dict(slides=len(slides),pptx=page_id,pdf=pdf_id,output=str(a.output)),ensure_ascii=False))

if __name__=='__main__':
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('pptx',type=Path)
    p.add_argument('pdf',type=Path)
    p.add_argument('output',type=Path)
    p.add_argument('--previous',type=Path)
    p.add_argument('--source',type=Path,action='append',default=[])
    try:
        args=p.parse_args()
        import pymupdf as pdf
        from pptx.exc import PackageNotFoundError
        try:write_sheet(args)
        except PackageNotFoundError:p.error("请核对 PPTX 路径和文件格式")
    except ImportError as e:p.error('依赖未就绪，请先运行 scripts/run.py doctor。'+str(e))
    except (OSError,ValueError,RuntimeError,KeyError,BadZipFile) as e:p.error(str(e))

