"""Locate readings in indexed page text and flag numbers unique to speaker notes."""
import json
import re
import unicodedata
from pathlib import Path

def norm(t):
    return re.sub(r'\s+',' ',unicodedata.normalize('NFKC',t.replace('\xad',''))).strip()

def visible_text(slide):
    def walk(shapes):
        for a in shapes:
            if hasattr(a,'shapes'):yield from walk(a.shapes)
            if a.has_text_frame and not a.name.startswith('source_'):yield a.text
            if a.has_table:
                for c in a.table.iter_cells():yield c.text
            if a.has_chart:
                for s in a.chart.series:
                    yield str(s.name)
                    yield ' '.join(map(str,s.values))
    return '\n'.join(walk(slide.shapes))

_NOTE_NUMBER=re.compile(r'(?<![\d.])[+−-]?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?%?(?!\d)')

def audit(deck):
    """A number absent from editable text may still be in a picture."""
    for n,slide in enumerate(deck.slides,1):
        if not slide.has_notes_slide:continue
        notes=slide.notes_slide.notes_text_frame
        if notes is None or not notes.text.strip():continue
        visible=set(_NOTE_NUMBER.findall(norm(visible_text(slide))))
        hits=[]
        for sentence in norm(notes.text).split('。'):
            missing=[v for v in dict.fromkeys(_NOTE_NUMBER.findall(sentence)) if v not in visible]
            if missing:
                hits.append(dict(kind='备注读数',quote=sentence,unmatched=missing,
                                 action='可编辑正文未检出相同读数，对照原图和原件。'))
        if hits:yield dict(page=n,candidates=hits)


_DECIMAL=re.compile(r'(?<![\d.])\d+\.\d{2,}(?!\d|\.\d|[eE][-+]?\d)')


def source_lines(paper,targets):
    """Use only the indexed local page text next to the actual opening image."""
    from file_records import digest,load
    image=paper.get('image') if isinstance(paper,dict) else None
    if not targets or not isinstance(image,(str,Path)):return {}
    image=Path(image)
    index=image.parent/'evidence.json'
    if image.name!='p01.png' or not index.is_file():return {}
    record=load(index)
    if not isinstance(record,dict) or not record.get('text_index'):return {}
    cache=record['text_index']
    if digest(image)!=cache['opening']:raise ValueError('导读原页已改变')
    found={}
    for page,stamp in enumerate(cache['pages'],1):
        p=image.parent/f'p{page:02}.txt'
        if digest(p)!=stamp:raise ValueError(f'取材文本第 {page} 页已改变')
        src=p.read_text('utf8').splitlines()
        for line,raw in enumerate(src):
            clean=norm(raw)
            if re.search(r'https?://|doi\.org|^doi\s*:',clean,re.I):continue
            for m in _DECIMAL.finditer(clean):
                value=m[0]
                if value not in targets:continue
                before=norm(' '.join(src[max(0,line-3):line])+' '+clean[:m.start()])
                after=norm(clean[m.end():]+' '+' '.join(src[line+1:line+2]))
                # A table extracted one cell per line loses its column headings.
                cue='' if not re.search(r'[a-zA-Z]{3}|[\u4e00-\u9fff]',clean) else before[-156:]+' '+value+' '+after[:48]
                found.setdefault(value,[]).append((page,line+1,cue))
    return found


def trace_readings(path,paper,data):
    """Map editable slide readings to source locations when the source is indexed."""
    if not isinstance(paper,dict) or not paper.get('image'):return
    from pptx import Presentation
    rows=[]
    titles={s['title'] for s in data}
    for i,slide in enumerate(Presentation(path).slides,1):
        if not any(a.name.startswith(('heading_','lead_','body_','source_')) for a in slide.shapes):
            if not any(a.has_text_frame and a.text.strip() in titles for a in slide.shapes):continue
        rows.append(('实页 '+str(i),visible_text(slide)+'\n'+
                     '\n'.join(a.text for a in slide.shapes if a.has_text_frame and a.name.startswith('source_'))))
    labels={}
    for label,text in rows:
        for value in dict.fromkeys(_DECIMAL.findall(norm(text))):
            labels.setdefault(value,[]).append(label)
    try:
        found=source_lines(paper,labels)
    except (ValueError,KeyError,OSError,TypeError) as e:
        print('无法使用读数索引，回原件查证。',e)
        return
    if not found:return
    lines=['# 原文读数定位','','仅列同值位置。核对正负号、表头、单位和条件。']
    for value,tags in labels.items():
        hits=found.get(value)
        if not hits:continue
        loc='、'.join(f'p{p:02} L{n}' for p,n,_ in hits)
        lines.append(f"- {' / '.join(tags)}　{value} → {loc}")
        if len(hits)==1 and hits[0][2]:lines.extend(['','    …'+hits[0][2]+'…',''])
        elif len(hits)>1:lines[-1]+='　（多处同值）'
    dest=Path(path).with_name('reading-sources.md')
    dest.write_text('\n'.join(lines)+'\n','utf8')
    print('原文读数定位',dest)

def save(items,path):
    items=list(items)
    Path(path).write_text(json.dumps(items,ensure_ascii=False,indent=2),'utf8')
    if items:print('备注读数定位',path)

if __name__=='__main__':
    import sys
    from pptx import Presentation
    save(audit(Presentation(sys.argv[1])),sys.argv[2])
