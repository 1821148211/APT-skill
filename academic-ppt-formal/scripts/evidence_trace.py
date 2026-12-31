"""Reverse the source-to-talk mapping. Leads for the author only, never slide copy."""
from pathlib import Path
import hashlib
import json
import re
from unicodedata import normalize

RESULT = re.compile(r'\bwe (?:also )?(?:find|found|observe[d]?|measur(?:e|ed)|estimat(?:e|ed)|obtain(?:ed)?|derive[d]?|determin(?:e|ed)|report(?:ed)?)\b|(?:本研究|我们|实验|结果).{0,8}(?:测得|得到|估计|发现|表明)', re.I)
MEASURE = re.compile(r'(?<![\w.])\d+(?:\.\d+)?\s*(?:[μµumkcnpMGT]?(?:m|g|Hz|s|Pa|V|A|W|Ω|J|F|K|L|B)|%|°[CF]|min|h)(?![a-z])|\d+(?:\.\d+)?\s*(?:个百分点|小时|秒钟|千米|毫米|微米|摄氏度|倍|%)', re.I)
def _compact(t):
    return ''.join(normalize('NFKC',t).split())

def source_leads(folder,record,facts):
    """Use only the locally indexed, digest-matched text, never PDF-provided paths."""
    mentions=' '.join(a['loc']+' '+a['observation'] for a in facts)
    labels=set(re.findall(r'(?:表|[Tt]ab(?:le)?\.?)\s*(\d+)',mentions))
    for f in record.get('figures') or ():
        if not isinstance(f,dict) or f.get('ambiguous'):continue
        key=re.fullmatch(r'表(\d+)',str(f.get('label','')))
        if key and key[1] not in labels:
            yield f"第{f.get('page')}页 {f['label']} 未找到对应表号。检查这组对照是否已用文字取材。"
    cited=set()
    for a in facts:
        m=re.fullmatch(r'(\d+):(\d+)(?:-(\d+))?',a['loc'])
        if m:
            cited.update((int(m[1]),i) for i in range(int(m[2]),int(m[3] or m[2])+1))
    known=_compact(mentions)
    seen=set()
    for n,digest in enumerate((record.get('text_index') or {}).get('pages') or [],1):
        page=Path(folder)/'material'/f'p{n:02}.txt'
        if not page.is_file():continue
        data=page.read_bytes()
        if hashlib.sha256(data).hexdigest()!=digest:continue
        lines=normalize('NFKC',data.decode('utf-8-sig')).splitlines()
        for i,line in enumerate(lines,1):
            if not RESULT.search(line) or (n,i) in cited:continue
            span=' '.join(lines[i-1:i+2])
            start=RESULT.search(span)
            cue=re.split(r'(?<=[.!?])\s+[A-Z]|[。！？]',span[start.start():],1)[0][:195]
            match=MEASURE.search(cue)
            if not match:continue
            unit=_compact(match.group())
            if unit in seen or unit in known:continue
            seen.add(unit)
            yield f'第{n}页 {i}–{min(len(lines),i+2)} 行附近有结果量 {unit}。回原文区分测量值、模型输入与假设。'

def selection(facts,topics,*,spoken=None):
    used={a['id'] for _,_,refs in topics for a in refs}
    for a in facts:
        if a['id'] not in used:
            yield '未关联',f"观察 {a['id']}（{a['loc']}）　{a['observation']}"

def review(outline,facts,topics=None,spoken=None,*,out=None):
    if not facts:return
    base=Path(outline).resolve().parent
    record=json.loads((base/'material/evidence.json').read_text('utf-8-sig'))
    checks=list(selection(facts,topics,spoken=spoken)) if topics is not None else []
    checks.extend(('取材',s) for s in source_leads(base,record,facts))
    lines=['# 证据回查（内部）','','核实会改变结论的发现、对照和条件。匹配结果仅供定位。']
    for kind in ('取材','未关联'):
        group=[msg for k,msg in checks if k==kind]
        if group:lines+=['','## '+kind,*['- '+s for s in group]]
    dest=(Path(out) if out else base)/'evidence-review.md'
    dest.write_text('\n'.join(lines)+'\n','utf8')
    if checks:print('原件定位',dest)
    return checks
