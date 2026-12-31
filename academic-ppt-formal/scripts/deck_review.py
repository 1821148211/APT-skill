"""Structural checks on the actual deck; no reliance on slide factory names."""
from collections import defaultdict
from pptx import Presentation
import re
from file_records import digest

# Editorial cues require context, especially in quotations and speaker notes.
_EDITORIAL = re.compile(
    r'请补充(?:来源|出处|数据|图表|引用)|(?:此处|这里)(?:插入|补充|替换为)(?:原图|图表|图片|数据|引用)'
    r'|不要上屏|回查原[件文]|待(?:核实|补充|复核|确认)|(?:仍需|尚需|有待)(?:进一步)?(?:验证|研究|探讨)'
    r'|pendingverification|tobe(?:verified|confirmed|checked)',re.I)


def wording_hits(xml):
    """Inspect each text object independently."""
    import unicodedata
    chunks=[''.join(t.text or '' for t in node.iter() if isinstance(t.tag,str) and t.tag.endswith(('}t','}v')))
            for node in xml.iter() if isinstance(node.tag,str)
            and node.tag.endswith(('}txBody','}rich','}v','}textBody'))]
    hits=set()
    for chunk in chunks:
        text=unicodedata.normalize('NFKC',chunk)
        text=re.sub(r'[\s\u00ad\u200b-\u200f\u2060\ufeff]','',text)
        for match in _EDITORIAL.finditer(text):
            if match.group() not in hits:
                hits.add(match.group())
                yield match.group()


def wording_errors(path):
    """Inspect the saved package, including hidden slides, notes and chart text."""
    from zipfile import ZipFile
    from xml.etree import ElementTree as ET
    from delivery_preflight import presentation_slide_parts, relationships
    labels={'notesSlide':'讲稿','chart':'图表','diagramData':'图解',
            'diagramDrawing':'图解','slideLayout':'版式','slideMaster':'母版'}
    with ZipFile(path) as package:
        seen=set()
        def scan(part,where):
            if part in seen:return
            seen.add(part)
            xml=ET.fromstring(package.read(part))
            for hit in wording_hits(xml):
                yield f'{where}「{hit}」核对是否为编辑残留或多余辩解。只保留影响判断的事实。'
            for kind,target,external in relationships(package,part).values():
                if not external and kind in labels:
                    yield from scan(target,where.split('·')[0]+'·'+labels[kind])
        for i,part in enumerate(presentation_slide_parts(package),1):
            yield from scan(part,f'第 {i} 页·页面')

def cover_fields(page):
    """Recognize the complete native shell or the portable title-only family."""
    import template_guard as t
    names=[a.name for a in page.shapes]
    portable={'portable_'+r for r in ('cover_title','cover_kicker','presenter','date','affiliation')}
    if ('portable_cover_title' in names and set(names)<=portable and len(names)==len(set(names))
            and all(a.has_text_frame and int(a.shape_type)==1 for a in page.shapes)):
        return set(names)
    fields=set(t.RULE['cover']['fields'])
    if not fields<=set(names) or not t.donor_path('cover').is_file():return set()
    with t.donor('cover') as src:
        original=t.objects(t.ET.fromstring(src.read(t.presentation_slide_parts(src)[0])))
    actual=t.objects(t.ET.fromstring(page._element.xml))
    if len(original)==len(actual) and all(t.cover_object_signature(x,y) for x,y in zip(original,actual)):
        return fields
    return set()

def inventory(path,registered=()):
    deck=path if hasattr(path,'slides') else Presentation(path)
    W,H=deck.slide_width,deck.slide_height
    rows={}
    for n,page in enumerate(deck.slides,1):
        if page._element.get('show') in ('0','false'):continue
        if str(n) not in registered and n==1 and cover_fields(page):continue
        shapes=list(page.shapes)
        words=[a for a in shapes if a.has_text_frame and a.text.strip()]
        title=next((a.text.strip() for a in words if a.top<.12*H),'')
        top=.12 if str(n) in registered else .20
        body=[a for a in shapes if a.top is not None and top*H<=a.top<.92*H]
        text=[a for a in body if a.has_text_frame and a.text.strip()]
        art=[a for a in body if int(a.shape_type) in (3,6,13,19) and a.width*a.height>.035*W*H]
        if str(n) not in registered and not art and len(text)<2:continue
        if str(n) not in registered and title=='文献导读' and n==2:continue
        if not title:title=next((a.text.strip() for a in words),'')
        anchors=[a.text.strip() for a in text]
        for obj in body:
            if obj.has_table:anchors.extend(c.text.strip() for c in obj.table.iter_cells())
            if obj.has_chart:
                for plot in obj.chart.plots:
                    anchors.extend(str(cat.label) for cat in getattr(plot,'categories',()))
        rows[str(n)]=dict(title=title,visible=anchors)
    return rows

def complete(v):
    return isinstance(v,str) and bool(v.strip())

def validate_outline(outline):
    import copy
    outline=copy.deepcopy(list(outline))
    for i,item in enumerate(outline,1):
        if not isinstance(item,dict) or not item.get('title') or not all(complete(item.get(k)) for k in ('question','evidence','layout')) or not isinstance(item.get('anchor'),str) or not item['anchor'].strip() or not isinstance(item.get('series',''),str) or not all(isinstance(x,str) and x.strip() for x in item.get('fixed',[])):
            raise ValueError(f'第{i}个正文计划需 title、question、evidence、layout 和可在正文找到的 anchor')
    return outline

def verify_content(rows,plans,total=None):
    # Unregistered pages in a local revision have no authoring outline to reconstruct.
    errors=[]
    for n,item in plans.items():
        row=rows.get(n)
        if row is None:continue
        if row['title']!=item.get('title'):
            errors.append(f'第{n}页页眉与登记的标题不符')
        anchor=item.get('anchor')
        if not item.get('fact') and anchor and not any(anchor.strip() in v for v in row['visible']):
            errors.append(f'第{n}页未找到登记的正文依据')
    return errors

def paired_sections(slide,W,H):
    # Detect the actual two framed evidence regions; ignore function names and tag styles.
    if len(slide._element.xpath('./p:cSld/p:spTree/p:sp[p:spPr/a:prstGeom[@prst="rect"] and not(p:txBody//a:t[normalize-space()])]'))<2:return ''
    objects=[s for s in slide.shapes if (top:=s.top) is not None and .19*H<top<.94*H]
    frames=[s for s in objects if .36*W<s.width<.54*W and s.height>.22*H
            and int(s.shape_type)==1 and not s.text.strip()
            and s._element.xpath('./p:spPr/a:prstGeom[@prst="rect"]')]
    for left in frames:
        for right in frames:
            if right.left<left.left+left.width or abs(left.top-right.top)>.04*H:continue
            if abs(left.width-right.width)>.06*W or abs(left.height-right.height)>.06*H:continue
            def within(frame):
                return [s for s in objects if s!=frame and frame.left<=s.left+s.width/2<=frame.left+frame.width
                        and frame.top<=s.top+s.height/2<=frame.top+frame.height]
            lanes=[within(f) for f in (left,right)]
            if not all(lanes):continue
            pics=[[s for s in lane if int(s.shape_type)==13] for lane in lanes]
            if all(pics):
                if all(max(s.width for s in images)<.5*left.width for images in pics):
                    return '两图偏窄。请按放映尺寸核对标尺和读数。若两图同尺度且可辨，保留原比例。'
                continue
            if any(int(s.shape_type) in (3,6,13,19) for lane in lanes for s in lane):continue
            bottom=max(f.top+f.height for f in (left,right))
            tail=[s for s in objects if s.top>=bottom and s.width>.65*W and s.has_text_frame and s.text.strip()]
            if len(tail)>=2 and not any(int(s.shape_type)==9 or
                    s._element.xpath('./p:spPr/a:prstGeom[@prst="downArrow"]') for s in objects if s.top>=bottom):
                return '两个证据组下方有多行说明，核对共同结果和独立结果的归属。'
    return ''

def evidence_cues(slide):
    """Prompt a specific reading test. A raster may already contain the answer."""
    from template_guard import RULE
    from delivery_preflight import NS
    root=slide._element.find('p:cSld/p:spTree',NS)
    text={}
    for node in root.findall('p:sp',NS):
        props=node.find('p:nvSpPr/p:cNvPr',NS)
        if props is not None:
            text[props.get('name','')]=''.join(t.text or '' for t in node.iterfind('p:txBody//a:t',NS)).strip()
    fields=RULE['cover']['fields']
    if set(fields)<=text.keys() and not any(text[k] for k in fields if k!='封面标题'):
        yield '封面署名区全空。仅当已有真实署名、单位或日期时补入对应位置。未知留空符合模板要求。'
    source=''.join(t for k,t in text.items() if k.startswith('source_'))
    visible=''.join(t for k,t in text.items() if not k.startswith('source_'))
    for word in re.findall(r'虚线|实线|点线|粗线|细线|空心[点圆方]|实心[点圆方]|[一二三四五六七八九十百\d]+裁剪',source):
        if word not in visible:
            yield f'页脚提到「{word}」。遮住来源，若读不出线型、符号或评测条件，将对应说明移到图例或表头。'
            break
    for table in root.xpath('./p:graphicFrame//a:tbl'):
        rows=table.xpath('./a:tr')
        if len(rows)<3:continue
        for i,cell in enumerate(rows[0].xpath('./a:tc')):
            label=''.join(cell.xpath('.//a:t/text()'))
            if not re.search('差值|增减|变化量|变化率|增幅|降幅',label):continue
            cells=[c for row in rows[1:] for c in row.xpath('./a:tc')[i:i+1]]
            values=[''.join(c.xpath('.//a:t/text()')).strip() for c in cells]
            if (any(re.match(r'[+＋]\d',v) for v in values) and any(re.match(r'[-−－]\d',v) for v in values)
                    and not any(c.xpath('.//a:rPr[@b="1" or @b="true"]') for c in cells)):
                yield f'「{label}」同时有正负值。查数保留表格，讲方向时将两组带符号读数与各自基准同行突出，核对相减顺序。'
                break
def composition_watch(doc,*,evidence=False):
    """Review cues only. Narrow images and open groups can be intentional."""
    watch=defaultdict(list)
    for n,sl in enumerate(doc.slides,1):
        if sl._element.get('show') in ('0','false'):continue
        if evidence:
            for cue in evidence_cues(sl):watch[cue].append(str(n))
        kind=paired_sections(sl,doc.slide_width,doc.slide_height)
        if kind.endswith('。'):watch[kind].append(str(n))
    return dict(watch)

def check(path,review=None,plans=None):
    # One read-only snapshot per deck and check. Never cache across revisions.
    doc=Presentation(path)
    from relation_check import verify
    raw=plans or {}
    records={n:v['research'] for n,v in (plans or {}).items() if v.get('research')}
    rows=inventory(doc,records)
    plans={n:v['intent'] for n,v in (plans or {}).items() if v.get('intent') and n in rows}
    issues=[]
    editorial=list(wording_errors(path))
    if records:
        for n,v in records.items():
            try:
                if n not in rows:raise ValueError('未找到正文页')
                if (v['required']['regions']!=len(raw[n].get('region_links',[])) or
                    v['required']['zooms']!=len(raw[n].get('focus_rows',[])) or
                    ('native' in v['required'] and v['required']['zooms']+v['required']['native_zooms']!=len(raw[n].get('zoom_pairs',[])))):raise ValueError('缺少框选或放大对应')
                issues.extend(f'第 {n} 页 '+s for s in verify(doc.slides[int(n)-1],v))
                plans[n]={k:w for k,w in v.items() if k not in ('objects','required')}
                if v['required'].get('trial'):plans[n]['trial']=True
            except (KeyError,ValueError,IndexError,AttributeError,TypeError) as exc:
                issues.append(f'第 {n} 页关系回读失败 {exc}')
    plan=dict(sha256=digest(path),pages=plans,wording_watch=editorial)
    plan['layout_watch']=composition_watch(doc,evidence=True)
    errors=issues
    r=review or {}
    if r and r.get('sha256')!=plan['sha256']:return plan,errors+['稿件已变，重新对照实页更新复核记录']
    if any(v.get('fact') and n not in records for n,v in r.get('pages',{}).items()):
        errors.append('旧检查中有已登记的正文，缺少同版 .layout.json，不能跳过关系回读')
    errors.extend(verify_content(rows,plans))
    return plan,errors
