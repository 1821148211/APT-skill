"""Native portable and preset blue authoring helpers. Import from a working script. All dimensions in pt."""
from copy import deepcopy
from hashlib import sha256
import json
from pathlib import Path
from PIL import Image
from pptx import Presentation
from pptx.util import Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.dml.color import RGBColor
from template_guard import PROFILE, donor, donor_path
from native_style import read_role, FIXED_LABELS, source_label

C = PROFILE["colors"]


def _quantities(value):
    """One scientific quantity. The same spans are inspected in WPS glyph lines without spaces."""
    import re
    return re.finditer(
        r'(?<![A-Za-z0-9.])[+−-]?\d+(?:[,.]\d+)*[ \u00a0]*'
        r'(?:(?:×[ \u00a0]*\d+(?:\.\d+)?)(?:[ \u00a0]*×[ \u00a0]*\d+(?:\.\d+)?)?(?![A-Za-z0-9])|'
        r'个百分点|倍(?!率|频|数|增)|[%％‰℃]|°C|'
        r'(?:[fpnuμµmkKMGTPE]?(?:FLOPS|FLOP/s|OPS|IPS|Hz|Pa|V|Ah|A|Wh|W|Ω|J|mol|g|s|m|B/s|B)|min|rpm)'
        r'(?![A-Za-z0-9_/]))',value)


def _inline_groups(value):
    # Avoid adding manual soft breaks through compact references, units or statistics.
    import re
    # Keep a compact factor or function with its argument. Do not pull
    # the tail of a word or the preceding sentence into a parenthesis.
    factor=r'(?<![A-Za-z0-9α-ωΑ-Ω])(?:[A-Za-zα-ωΑ-Ω]|sin|cos|tan|exp|log|ln|sqrt)'
    argument=r'(?:（[^（）\n\v]{1,22}）|\([^()\n\v]{1,22}\))'
    return re.finditer(rf'(?:{factor})?{argument}' + r'|\[[^\[\]\n\v]{1,22}\]|【[^【】\n\v]{1,22}】',value)


def _can_break(value,k):
    return not any(g.start()<k<g.end() for g in _inline_groups(value))


def _three_lines(value,net,size,red,prefix):
    """Balance a long Chinese paragraph only when it already takes three lines."""
    if (net<170 or len(value)<20 or len(value)>160 or
            any(c in value for c in '\v\t\r\n') or not any(c in value for c in '。；，')):
        return ()
    from evidence_parts import _text_span,_face
    if _face(False,size,False) is None or _face(True,size,False) is None:return ()
    widths=[0.]
    for i,ch in enumerate(value):
        widths.append(widths[-1]+_text_span(ch,size,i in red or i<prefix))
    total=widths[-1]
    if not 2*net+3<total<2.89*net:return ()
    breaks=[i for i,ch in enumerate(value[:-1],1)
            if ch in '，。；！？' and _can_break(value,i) and i>=prefix and not (i-1 in red and i in red)
            and not value[i].isspace() and value[i] not in '，。！？、；）》】”’％℃']
    choices=[]
    for i in breaks:
        for j in breaks:
            if j<=i:continue
            lines=(widths[i],widths[j]-widths[i],total-widths[j])
            if max(lines)>.969*net or min(lines)<.18*total:continue
            cost=(max(lines)-min(lines))/total+.025*sum(value[k-1]=='，' for k in (i,j))
            choices.append((cost,(i,j)))
    if choices:return min(choices)[1]
    # A single explicit break can keep a whole final sentence with its subject.
    for i in breaks:
        first,last=widths[i],total-widths[i]
        if value[i-1] in '。；' and 1.48*net<first<1.90*net and .45*net<last<.95*net:
            return (i,)
    return ()



def _phrase_cuts(value,net,size,marked,prefix):
    """保留天然段落行数。常规标点换行失败时，尝试在修饰语、分句或动宾边界处换行。"""
    import re
    from math import ceil
    from evidence_parts import _text_span,_face
    if not 12<=len(value)<=150 or net<150 or any(c in value for c in '\t\v\n\r') or not re.search('[一-龥]',value):return ()
    if _face(False,size,False) is None or _face(True,size,False) is None:return ()
    widths=[0.]
    for i,c in enumerate(value):
        widths.append(widths[-1]+_text_span(c,size,i<prefix or i in marked))
    total=widths[-1]
    n=ceil(total/net)
    if n not in (2,3) or total<(n-1)*net+max(size*.9,.045*net):return ()
    safe=.969 if re.search('[a-zA-Z0-9]',value) else .989
    if total>safe*net*n:return ()
    candidates={}
    for cost,pat in [(0,r'(?<=[。，？！；])'),(.08,r'(?=之比|之差|之和|之积|就能|便能|就会|但在|因此|而在|从而|其中|仍需|此时|分别|也就|反而|对于|并且|随后|同时|要靠|需要|取决于|有助于|主要由|可以|无法|再用|不能|才会|才能|表明|说明|得到|并用|不再|超过|不足以|来自|可能|则是)'),
                     (.12,r'(?<=[的后])'),(.14,r'(?=达到|降至|升至|保持在|上升到|降到|增至|减至|超过|低于|高于)(?=.{2,3}\s*[+−-]?\d)'),(.16,r'(?<=区分)|(?<=判断)|(?<=对比)|(?<=比较)|(?<=验证)|(?<=采用)|(?<=确定)|(?<=保持)|(?<=观察)')]:
        for match in re.finditer(pat,value):
            k=match.start()
            if not _can_break(value,k) or k<max(3,prefix) or k>len(value)-3 or k in marked and k-1 in marked:continue
            if value[k].isspace() or value[k] in '，。？！）》；、：”％℃' or value[k-1] in '（“【':continue
            if value[k:k+2]=='同时' and value[k-1] in '相不同协共雷异如':continue
            if value[k-1]=='后' and value[k-2] in '最背前往随落先而之以身事术':continue
            if value[k-1]=='的' and re.match('[一-龥]{1,2}[，。？！；]',value[k:]):continue
            if cost and not re.match('[一-龥]',value[k]):continue
            candidates.setdefault(k,cost)
    for group in _inline_groups(value):
        k=group.start()
        if k>=max(prefix,3) and not (k in marked and k-1 in marked) and _can_break(value,k):
            candidates.setdefault(k,.10)
    choices=[]
    # Style boundaries express an author's intended grouping. Use them as
    # fallback cuts, including in sentences with no convenient punctuation.
    for k in sorted(marked):
        if k-1 in marked or k<max(prefix,3) or not _can_break(value,k):continue
        if value[k] in '了的着过，。！？、；：）》】”’％℃' or value[k-1] in '（“【':continue
        if value[k].isspace() or re.search(r'[A-Za-z0-9.][A-Za-z0-9.%]',value[k-1:k+1]):continue
        candidates.setdefault(k,.10)
    # Prefer the join between parallel labels to breaking a term in half.
    # Require a shared suffix and an explicit comparison or modifier.
    for pair in re.finditer(r'([一-龥])[与和](?=[一-龥]{1,6}\1(?:的|分别|相比|均|各|在))',value):
        for k,cost in ((pair.start()+1,.19),(pair.end(),.21)):
            if k>=max(prefix,3) and _can_break(value,k) and not (k-1 in marked and k in marked):
                candidates.setdefault(k,cost)
    # A comparison can introduce a full noun phrase, not just a bare number.
    for m in re.finditer(r'(?:均|都|也|还|却|则)?(?:高于|低于|大于|小于|接近|相当于|不同于|取决于|来自|分别为)',value):
        k=m.start()
        if k<max(prefix,3) or not _can_break(value,k) or k in marked and k-1 in marked:continue
        if value[k-1] in '不未没并更略远最明显著稍较均都比超过（“【':continue
        candidates.setdefault(k,.12)
    # Last resort near a predicted wrap. Keep existing grammatical cuts ahead
    # of quantity starts and never split a marked phrase to force a fit.
    units=set()
    for g in _quantities(value):
        k=g.start()
        if k<max(prefix,3) or k in marked and k-1 in marked or not _can_break(value,k):continue
        if any(widths[k]-.02*net<=j*net<=widths[g.end()]+.06*net for j in range(1,n)):
            units.add(k)
            candidates.setdefault(k,1.)
    for start,penalty in candidates.items():
        for end in ([len(value)] if n==2 else [v for v in candidates if v>start]):
            parts=[widths[start],widths[end]-widths[start]]
            if n==3:parts.append(total-widths[end])
            # Let a complete emphasized end phrase take the shorter line.
            tail=n==2 and start in marked and start-1 not in marked and all(
                i in marked or c in ' 。！？；' for i,c in enumerate(value[start:],start))
            floor=min(.47*net,.59*total/n)
            if max(parts)>safe*net or min(parts[:-1])<floor or parts[-1]<(min(floor,.265*total) if tail else floor):continue
            if n==3 and min(penalty,candidates[end])>0 and end not in units and not any(
                    g.start()==start and g.end()<=end for g in _inline_groups(value)):continue
            cuts=(start,) if n==2 else (start,end)
            if any(len(t.strip('，。'))<3 for t in [value[:start],value[start:end]]):continue
            cost=sum(candidates[k] for k in cuts)+(max(parts)-min(parts))/total
            choices.append((cost,cuts))
    if choices:return min(choices)[1]
    # Leave an already full first line to the renderer. Break before the
    # endangered quantity on the second, with ample room on the last.
    if n==3:
        for end in sorted(units):
            if 1.65*net<widths[end]<1.92*net and .55*net<total-widths[end]<safe*net:
                return (end,)
    # If the complete first sentence is nearly a full line, let WPS handle
    # that line and only move the final clause, preserving three lines.
    if n==3:
        for end in sorted(candidates,reverse=True):
            if value[end-1] not in '，；。' or not .42*net<total-widths[end]<.93*net:continue
            if any(value[i-1] in '。；！？' and .77*net<widths[i]<=net
                   and .38*net<widths[end]-widths[i]<safe*net for i in candidates if i<end):
                return (end,)
    return ()



def _body_break(value,net,size,red,prefix):
    """Prefer a semantic break to a short tail or a split quantity. No content rewrites."""
    if ('\v' in value or net<120 or len(value)<9 or len(value)>160 or
            not any(c in value for c in '，。！？；、') or any(c in value for c in '\t\r\n')):
        return None
    from evidence_parts import _text_span,_face
    if _face(False,size,False) is None or _face(True,size,False) is None:
        return None
    widths=[0.]
    for i,ch in enumerate(value):
        widths.append(widths[-1]+_text_span(ch,size,i in red or i<prefix))
    total=widths[-1]
    if not 1.025*net<total<1.94*net:return None
    choices=[]
    for i,ch in enumerate(value[:-1],1):
        if not _can_break(value,i) or ch not in '，。！？；、' or i<prefix or (i-1 in red and i in red):continue
        if value[i].isspace() or value[i] in '，。、；：？！）》】”’％℃':continue
        a,b=widths[i],total-widths[i]
        if max(a,b)>net*.974 or min(a,b)<.30*total:continue
        penalty=.13 if ch=='、' else 0 if ch in '。！？' else .035
        choices.append((abs(a-b)/total+penalty,i))
    if choices:return min(choices)[1]
    import re
    # A short parenthesis can sit on its own line when the first line is otherwise full.
    for group in _inline_groups(value):
        i=group.start()
        if i<max(2,prefix) or not _can_break(value,i) or (i-1 in red and i in red):continue
        a,b=widths[i],total-widths[i]
        if max(a,b)<=net*.969 and min(a,b)>=total*.25:
            choices.append((abs(a-b)/total,i))
    if choices:return min(choices)[1]
    # Keep the endpoint and its unit on one line when a value pair spans both.
    for m in re.finditer(r"(?<=[\d秒钟时天周月年次轮圈])[ ]*(上升到|下降到|增加至|减少至|达到|降至|升至|变为|扩大到|缩短到)(?=\s*[+\-−]?\d)",value):
        i=m.start(1)
        a,b=widths[i],total-widths[i]
        if (_can_break(value,i) and i>=prefix and not (i-1 in red and i in red) and max(a,b)<net*.965
                and min(a,b)>=.35*total):choices.append((abs(a-b)/total,i))
    return min(choices)[1] if choices else None


def paragraph_cuts(value,net,size,marked,prefix_len=0):
    """Use the same segmentation for an individual box and a compact paragraph."""
    cut=_body_break(value,net,size,marked,prefix_len)
    if cut is not None:return (cut,)
    return _three_lines(value,net,size,marked,prefix_len) or _phrase_cuts(value,net,size,marked,prefix_len)


def _cell_marks(rows,emphasize,*,header=True):
    """1-based whole cells or a named, unambiguous part of one cell."""
    import re
    result={}
    for pair in emphasize:
        if not isinstance(pair,(tuple,list)) or len(pair) not in (2,3):
            raise ValueError('强调项写成 (行,列) 或 (行,列,格内原词)')
        i,j=pair[:2]
        if isinstance(i,str) and isinstance(j,str):
            if not header or not i.strip() or not j.strip():
                raise ValueError('按名称标记需表头、首列对象名和栏名')
            rr=[m for m,row in enumerate(rows,1) if m>1 and str(row[0])==i]
            cc=[n for n,title in enumerate(rows[0],1) if n>1 and str(title)==j]
            if len(rr)!=1 or len(cc)!=1:
                raise ValueError(f'找不到唯一数据格 {i!r} × {j!r}，核对首列与表头原文，重名时用含表头的行列号并带原值')
            i,j=rr[0],cc[0]
        if type(i)!=int or type(j)!=int or not 1<=i<=len(rows) or not 1<=j<=len(rows[i-1]):
            raise ValueError('Table indices start at 1 and include the header')
        text=str(rows[i-1][j-1])
        chunks=[(text,True)]
        if len(pair)==3:
            token=pair[2]
            if not isinstance(token,str) or not token.strip() or token!=token.strip() or len(text.splitlines())!=1:
                raise ValueError(f'第 {i} 行 {j} 列用单行原词标明要强调的读数')
            # A digit in a longer number is not another reading. Include the sign.
            start=r'(?<![\d.+\-−])' if token[0].isdigit() else ''
            end=r'(?!\d|\.\d|[eE][+\-−]?\d)' if token[-1].isdigit() else ''
            matches=list(re.finditer(start+re.escape(token)+end,text))
            if len(matches)!=1:
                raise ValueError(f'第 {i} 行 {j} 列找不到唯一完整的“{token}”。保留符号和精度，重名时包含相邻括号或单位。')
            match=matches[0]
            chunks=[(s,flag) for s,flag in [(text[:match.start()],False),(token,True),(text[match.end():],False)] if s]
        if (i,j) in result and result[i,j]!=chunks:
            raise ValueError(f'第 {i} 行 {j} 列强调冲突。不同指标优先分列。')
        result[i,j]=chunks
    return result


def fonts(run):
    props = run._r.get_or_add_rPr()
    for key, value in PROFILE["font"].items():
        tag = 'a:' + key
        node = props.find(qn(tag))
        if node is None:
            node = OxmlElement(tag)
            props.insert_element_before(node, *{'latin':['a:ea','a:cs','a:sym'], 'ea':['a:cs','a:sym'], 'cs':['a:sym']}[key])
        node.attrib.clear()
        node.set('typeface', value)


def _speaker_notes(slide,text):
    frame=slide.notes_slide.notes_text_frame
    if frame is None:raise ValueError('备注页没有正文占位，先核母版和备注载体。')
    frame.text=text
    if any('一'<=c<='鿿' for c in text):
        for para in frame.paragraphs:
            for run in para.runs:fonts(run)


def fill_field(shape, value, header=False, *, multiline=False):
    runs = [r for p in shape.text_frame.paragraphs for r in p.runs]
    parts=value.splitlines() if multiline else [value]
    if len(runs)!=1 or not multiline and '\n' in value:
        raise ValueError('Expected one native field: ' + shape.name)
    if multiline and (not parts or any(not t.strip() for t in parts)):
        raise ValueError('导读作者按姓名分行，保留完整人名，不加空行。')
    runs[0].text=parts[0]
    if not header:fonts(runs[0])
    # Preserve one native paragraph and the donor style, including hanging indent.
    for row in parts[1:]:
        p=shape.text_frame.paragraphs[0]
        p.add_line_break()
        run=deepcopy(runs[0]._r)
        run.find(qn('a:t')).text=row
        p._p.insert_element_before(run,'a:endParaRPr')


def contain(path, x, y, w, h):
    with Image.open(path) as im:
        f = min(w/im.width, h/im.height)
        a, b = im.width*f, im.height*f
    return (x+(w-a)/2, y+(h-b)/2, a, b)


def paint(a, fill, line=None):
    if fill:
        a.fill.solid()
        a.fill.fore_color.rgb = RGBColor.from_string(fill)
    else:
        a.fill.background()
    if line:
        a.line.width = Pt(1)
        a.line.color.rgb = RGBColor.from_string(line)
    else:
        a.line.fill.background()
    a._element.spPr.append(OxmlElement('a:effectLst'))


def block_shadow(shape):
    """Native downward shadow, matching the portable theme's second effect."""
    pr=shape._element.spPr
    if pr.find(qn('a:effectDag')) is not None:
        return
    effects=pr.find(qn('a:effectLst'))
    if effects is None:
        effects=OxmlElement('a:effectLst')
        pr.insert_element_before(effects,'a:scene3d','a:sp3d','a:extLst')
    if any(effects.find(qn('a:'+kind)) is not None for kind in ('outerShdw','innerShdw','prstShdw')):
        return
    shadow=OxmlElement('a:outerShdw')
    shadow.attrib.update(dict(blurRad='40000',dist='23000',dir='5400000',rotWithShape='0'))
    color=OxmlElement('a:srgbClr')
    color.set('val','000000')
    alpha=OxmlElement('a:alpha')
    alpha.set('val','35000')
    color.append(alpha)
    shadow.append(color)
    later={qn('a:reflection'),qn('a:softEdge')}
    effects.insert(next((i for i,e in enumerate(effects) if e.tag in later),len(effects)),shadow)
    return shadow


def opening_positions(heights, *, label_heights=None, bottom=None):
    """Keep the native rhythm while it fits. Spend whitespace, never type size."""
    import math
    profile=PROFILE['paper_opening']
    fields=profile['fields']
    start=fields[0]['label_box_pt'][1]
    if bottom is None:bottom=profile['summary']['box_pt'][1]
    measured=label_heights is not None
    if label_heights is None:label_heights=[f['label_box_pt'][3] for f in fields]
    if (len(heights)!=3 or len(label_heights)!=3 or
            not all(math.isfinite(x) and x>0 for x in (*heights,*label_heights,bottom))):
        raise ValueError('导读字段高度无效，请检查三组实测值')
    inner=[f['label_to_value_gap_pt'] for f in fields]
    gaps=[f['gap_after_value_pt'] for f in fields[:-1]]
    # The native header ends above 70 pt. Reserve one intra-group gap or more
    # between groups and before the fixed summary. Never move a protected bar.
    minimum=max(8.0,max(inner))
    required=sum(label_heights)+sum(heights)+sum(inner)+sum(gaps)
    excess=max(0,start+required+minimum-bottom)
    if excess:
        spare=sum(g-minimum for g in gaps)
        if spare>0:
            factor=max(0,1-excess/spare)
            gaps=[minimum+(g-minimum)*factor for g in gaps]
        start-=max(0,excess-max(0,spare))
        if start<70-1e-6:
            raise ValueError(f'导读题录还缺 {70-start:.1f} pt。保留完整题名及作者信息，先将逐行作者改为同行分隔，检查多余换行或使用规范的期刊简称。')
    positions=[]
    for i,h in enumerate(heights):
        baseline=start+label_heights[i]+inner[i]
        positions.append((start,baseline))
        # The native slide stores both measurements in whole EMUs before
        # positioning the next label. Portable layout uses unrounded points.
        end=Pt(baseline).pt+Pt(h).pt if measured else baseline+h
        start=end+(gaps[i] if i<len(gaps) else 0)
    return positions


def portable_opening(deck, title, author, journal, summary, image):
    """Use the shared paper profile on the anonymous master. No school assets."""
    from evidence_parts import _text_span
    profile=PROFILE['paper_opening']
    deck.contract['scenario']='single_paper'
    spec=deck._page('paper_opening')
    slide=deck._clone(deck.original,deck.layout)
    def bind(a,role):
        if role in profile['native_objects'] and role!='header':
            a.name=profile['native_objects'][role]
        spec['objects'].append(dict(role=role,shape_id=a.shape_id))
    fill_field(slide.shapes[0],profile['header']['text'],header=True)
    bind(slide.shapes[0],'header')
    spec['objects'][0]['text']=profile['header']['text']
    bind(slide.shapes[1],'header_rule')
    bind(slide.shapes.add_picture(str(image),*map(Pt,contain(image,*profile['issue_cover']['box_pt']))),'paper_cover')

    def field(role,text,box,style,indent=None):
        if not text.strip() or len(text.splitlines())!=1:raise ValueError(role+' 需非空单段内容')
        if indent:
            a=slide.shapes.add_textbox(*map(Pt,box))
        else:
            a=slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,*map(Pt,box))
            paint(a,style.get('fill'))
            if 'gradient' in style:
                a.fill.gradient()
                a.fill.gradient_angle=0
                for stop,pos in zip(a.fill.gradient_stops,(0,1)):
                    stop.position=pos
                    stop.color.rgb=RGBColor.from_string(style['gradient']['color'])
                color=a._element.xpath('./p:spPr/a:gradFill/a:gsLst/a:gs/a:srgbClr')[-1]
                alpha=OxmlElement('a:alpha')
                alpha.set('val','0')
                color.append(alpha)
        tf=a.text_frame
        tf.word_wrap=True
        tf.auto_size=MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT if indent else MSO_AUTO_SIZE.NONE
        tf.vertical_anchor=MSO_ANCHOR.TOP if indent else MSO_ANCHOR.MIDDLE
        para=tf.paragraphs[0]
        para.alignment=PP_ALIGN.CENTER if style['align']=='center' else PP_ALIGN.LEFT
        para.line_spacing=float(style['line_spacing'])
        pp=para._p.get_or_add_pPr()
        if indent:
            pp.set('marL',str(Pt(indent)))
            pp.set('indent',str(-Pt(indent)))
            for tag,key,v in [('buFont','typeface',style['bullet_font']),('buChar','char',style['bullet'])]:
                node=OxmlElement('a:'+tag)
                node.set(key,v)
                pp.append(node)
        else:pp.append(OxmlElement('a:buNone'))
        run=para.add_run()
        run.text=text
        run.font.size=Pt(style['pt'])
        run.font.bold=style['bold']
        run.font.color.rgb=RGBColor.from_string(style['color'])
        fonts(run)
        bind(a,role)
        return a

    groups=[]
    y=profile['fields'][0]['label_box_pt'][1]
    for k,text,f in zip(('title','author','journal'),(title,author,journal),profile['fields']):
        x,_,w,h=f['label_box_pt']
        name=source_label(text,f['label'],image=image) if k=='journal' else f['label']
        label=field('paper_'+k+'_label',profile['label']['prefix']+name,(x,y,w,h),profile['label'])
        y+=h+f['label_to_value_gap_pt']
        x,_,w,_=f['value_box_pt']
        style=dict(profile['value'],pt=f['value_pt'],bold=f['bold'],line_spacing=f['line_spacing'])
        # WPS calibration replaces the estimated heights with actual line bounds.
        import re
        rows=1
        line=''
        for token in re.findall(r'[A-Za-z0-9.:-]+\s*|.',text):
            if line and _text_span(line+token,style['pt'],style['bold'])>w-f['hanging_pt']-16:
                rows+=1
                line=''
            line+=token
        height=7.2+rows*style['pt']*1.21*style['line_spacing']
        value=field('paper_'+k,text,(x,y,w,height),style,f['hanging_pt'])
        groups.append((label,value,height))
        y+=height+f.get('gap_after_value_pt',0)
    gray=profile['summary']
    for (label,value,_),(y,top) in zip(groups,opening_positions([v[2] for v in groups])):
        label.top,value.top=Pt(y),Pt(top)
    if _text_span(summary,gray['pt'],True)>gray['box_pt'][2]-15:
        raise ValueError('导读内容超出版心。核对作者缩写和单行研究发现，不缩字或挤压题签。')
    field('paper_summary',summary,gray['box_pt'],gray)

class NativeDeck:
    """New work only. Talk() creates body samples, Talk(title=...) creates a full talk."""
    def __init__(self, title=None, *, presenter=None, date=None, affiliation='', paper=None, portable=False, kicker=None, catalog=None, cover_notes=None, opening_notes=None, closing_notes=None):
        if catalog is not None:
            import warnings
            warnings.warn('catalog 已停用，历史图库不会被读取',DeprecationWarning,stacklevel=2)
        if title is not None and (not isinstance(title,str) or not title.strip()):
            raise ValueError('Provide a title or omit it for body samples')
        for field,text,allowed in (('cover_notes',cover_notes,title),
                                   ('opening_notes',opening_notes,paper),
                                   ('closing_notes',closing_notes,title and not portable)):
            if text is None:
                continue
            if not allowed or not isinstance(text,str) or not text.strip():
                raise ValueError(f'{field} 需要对应的固定页和非空讲稿')
        self.closing_notes=closing_notes
        self.portable = portable
        if portable:
            if paper is not None and not title:raise ValueError('完整导读需要封面题名')
            self._start_portable(title, presenter, date, affiliation, kicker)
            if paper is not None:
                portable_opening(self,**paper)
                if opening_notes is not None:_speaker_notes(self.p.slides[1],opening_notes)
            if cover_notes is not None:
                _speaker_notes(self.p.slides[0],cover_notes)
            return
        if kicker is not None:
            raise ValueError('kicker only applies to a portable cover')
        if not title and any((presenter,date,affiliation)):
            raise ValueError('Cover details require a title')
        if paper and not title:
            raise ValueError('A complete paper talk needs a cover title')
        self.full = title is not None
        if self.full:
            with donor('closing'):
                pass
        with donor('body') as z:
            tpl = {k:[sha256(z.read(n)).hexdigest() for n in z.namelist()
                      if n.startswith('ppt/'+folder+'/') and n.endswith('.xml')]
                   for k,folder in [('layouts','slideLayouts'),('masters','slideMasters')]}
        self.contract = dict(schema_version=2, mode='full' if self.full else 'sample',
                             scenario='single_paper' if paper else 'research', template=tpl, slides={})
        self.pages = self.contract['slides']
        self.plan = {}
        self.closed = False
        origin = 'paper_opening' if paper else 'body'
        with donor(origin):
            self.p = Presentation(donor_path(origin))
        self.original = Presentation(donor_path('body')).slides[1]
        self.layout = self.p.slides[1].slide_layout
        ids = self.p.slides._sldIdLst
        for i in reversed(range(2)):
            if (i == 1 and not paper) or (i == 0 and not self.full):
                self.p.part.drop_rel(ids[i].rId)
                ids.remove(ids[i])
        if self.full:
            cover = self.p.slides[0]
            page = self._page('cover')
            values = dict(cover_title=title, presenter=presenter, date=date, affiliation=affiliation)
            for role,name in PROFILE['template_protection']['cover']['roles'].items():
                a = next(s for s in cover.shapes if s.name == name)
                fill_field(a, a.text if values[role] is None else values[role])
                page['objects'].append(dict(role=role,shape_id=a.shape_id))
            if paper:
                self._opening(**paper)
                if opening_notes is not None:
                    _speaker_notes(self.p.slides[1],opening_notes)
            if cover_notes is not None:
                _speaker_notes(cover,cover_notes)

    def _start_portable(self, title, presenter, date, affiliation, kicker):
        from io import BytesIO
        from zipfile import ZipFile
        from template_guard import start_blank
        if title is None and any((presenter,date,affiliation,kicker)):
            raise ValueError('Cover details require a title')
        stream=BytesIO()
        start_blank(stream)
        self.p=Presentation(stream)
        self.original=self.p.slides[0]
        self.layout=self.original.slide_layout
        ph=OxmlElement('p:ph')
        ph.set('type','title')
        self.original.shapes[0]._element.nvSpPr.nvPr.append(ph)
        ids=self.p.slides._sldIdLst
        self.p.part.drop_rel(ids[0].rId)
        ids.remove(ids[0])
        self.pages={}
        self.plan={}
        self.closed=False
        self.full=title is not None
        # Fingerprint the serializer's actual master/layout representation before authoring.
        buf=BytesIO()
        self.p.save(buf)
        with ZipFile(buf) as z:
            tpl={k:[sha256(z.read(n)).hexdigest() for n in z.namelist()
                    if n.startswith('ppt/'+folder+'/') and n.endswith('.xml')]
                 for k,folder in [('layouts','slideLayouts'),('masters','slideMasters')]}
        self.contract=dict(schema_version=2,mode='full' if self.full else 'sample',
                           scenario='other',template=dict(tpl,family='portable'),slides=self.pages)
        if not self.full:
            return
        cover=self.p.slides.add_slide(self.layout)
        page=self._page('cover')
        def line(role,text,y,h,size,color,fill=None,bold=False):
            if not text:
                return
            if not text.strip() or any(c in text for c in ('\n','\r')):
                raise ValueError('Use nonempty cover fields with natural wrapping')
            a=cover.shapes.add_shape(MSO_SHAPE.RECTANGLE,Pt(0),Pt(y),Pt(960),Pt(h))
            a.name='portable_'+role
            paint(a,fill)
            tf=a.text_frame
            tf.auto_size=MSO_AUTO_SIZE.NONE
            tf.word_wrap=True
            tf.vertical_anchor=MSO_ANCHOR.MIDDLE
            tf.margin_left=tf.margin_right=Pt(55)
            para=tf.paragraphs[0]
            para.alignment=PP_ALIGN.CENTER
            para.line_spacing=1.15
            r=para.add_run()
            r.text=text
            r.font.size=Pt(size)
            r.font.bold=bold
            r.font.color.rgb=RGBColor.from_string(C[color])
            fonts(r)
            page['objects'].append(dict(role=role,shape_id=a.shape_id,text=text,font_pt=size,
                                        bold=bold,text_rgb=C[color]))
        line('cover_kicker',kicker,65,54,22,'blue',bold=True)
        line('cover_title',title,142,176,36,'white',C['blue'],True)
        line('presenter',presenter,350,52,24,'blue',bold=True)
        line('affiliation',affiliation,406,44,18,'ink')
        line('date',date,459,40,18,'ink')

    def _page(self, role, **kw):
        if self.closed:
            raise ValueError('Already saved')
        spec = dict(page_role=role,objects=[],**kw)
        self.pages[str(len(self.pages)+1)] = spec
        return spec

    def _opening(self, title, author, journal, summary, image, heights=None):
        page = self._page('paper_opening')
        slide = self.p.slides[1]
        style = PROFILE['paper_opening']
        shapes = {k:next(a for a in slide.shapes if a.name == n) for k,n in style['native_objects'].items()}
        for role,a in shapes.items():
            page['objects'].append(dict(role=role,shape_id=a.shape_id))
        pic = shapes['paper_cover']
        old = pic._element.blip_rId
        _, rid = slide.part.get_or_add_image_part(str(image))
        pic._element.xpath('.//a:blip')[0].set(qn('r:embed'),rid)
        if old != rid:
            slide.part.drop_rel(old)
        pic.left,pic.top,pic.width,pic.height = map(Pt,contain(image,*style['issue_cover']['box_pt']))
        y = style['fields'][0]['label_box_pt'][1]
        for n,(key,value) in enumerate([('title',title),('author',author),('journal',journal)]):
            field = style['fields'][n]
            label = shapes['paper_'+key+'_label']
            if key == 'journal':
                caption = style['label']['prefix'] + source_label(value, field['label'],image=image)
                if label.text != caption:
                    fill_field(label, caption, header=True)
            label.top = Pt(y)
            a = shapes['paper_'+key]
            fill_field(a,value,multiline=key=='author')
            a.top = Pt(y+label.height.pt+field['label_to_value_gap_pt'])
            if heights is not None:
                a.height = Pt(heights[n])
            y = a.top.pt+a.height.pt+(field.get('gap_after_value_pt') or 0)
        fill_field(shapes['paper_summary'], summary)

    def _clone(self, source, layout):
        s = self.p.slides.add_slide(layout)
        # These pinned pages contain only the layout relationship.
        if any(not r.reltype.endswith('/slideLayout') for r in source.part.rels.values()):
            raise ValueError('Unexpected donor resources')
        s._element[:] = [deepcopy(e) for e in source._element]
        s._element.attrib.update(source._element.attrib)
        # python-pptx may cache the placeholder collection on creation.
        s.__dict__.pop('shapes',None)
        s.__dict__.pop('placeholders',None)
        return s

    def body(self, header, lead, purpose, source, notes='', *, focus=(), read='', originals=(), structure=None):
        if lead is not None and not isinstance(lead,str):raise TypeError('总述使用文字或留空')
        lead=lead if lead and lead.strip() else None
        if isinstance(source,dict):
            # The evidence item remains the single source of its display label.
            if focus==() and isinstance(source.get('keep'),list):
                # Alternatives are not display choices. Resolve those in the author script.
                if all(isinstance(v,str) and v.strip() for v in source['keep']):
                    focus=source['keep']
            if read=='':read=source.get('read','')
            if structure is None:structure=source.get('structure')
            source=source.get('source')
            if not isinstance(source,str) or not source.strip():
                raise ValueError('传入 evidence 对象时须包含非空 source')
        spec = self._page('body',page_purpose=purpose,claims=[],structure=structure)
        if isinstance(focus,str) or isinstance(originals,(str,Path)):
            raise TypeError('focus and originals must be sequences')
        self.plan[str(len(self.pages))] = dict(focus=list(focus),read=read,source=source,
                                              originals=[str(Path(f).resolve()) for f in originals])
        s = self._clone(self.original,self.layout)
        fill_field(s.shapes[0],header,header=True)
        page=Page(s,spec,lead,source,notes,self.plan[str(len(self.pages))],portable=self.portable)
        if self.portable:
            spec['objects'][0]['text']=header
            page.reg(s.shapes[1],'header_rule')
        return page

    def _finish(self):
        if self.full and not self.portable and self.pages[str(len(self.pages))]['page_role']!='closing':
            with donor('closing'):
                last = Presentation(donor_path('closing')).slides[-1]
                self._clone(last,self.p.slides[0].slide_layout)
            self._page('closing')
            if self.closing_notes is not None:
                _speaker_notes(self.p.slides[-1],self.closing_notes)
        self.contract['slide_count'] = len(self.pages)

class Page:
    profile=PROFILE
    colors=C
    theme=None
    summary_box=(34,462.1,892)
    content_limits=(960,512)

    @classmethod
    def on_template(cls,slide,*,primary,source,read,focus,structure,pale=None,tones=None,
                    lead=None,heading_box=None,source_box=None,summary_box=None,chart_font=None):
        """Add only new evidence to a template slide. Existing objects stay untouched.
        All coordinates are physical points. Save the parent presentation and p.plan.
        """
        from measure_slide_layout import template_palette
        lead=lead if lead and lead.strip() else None
        if lead is not None and not heading_box:raise ValueError('按母版正文起点给出 heading_box=(x,y,w)')
        from math import isfinite
        for box in (heading_box,source_box,summary_box):
            if box is not None and (len(box)!=3 or not all(isfinite(v) for v in box) or min(box)<0 or not box[2]):
                raise ValueError('模板文字区域用实际 (x,y,w)，单位 pt')
        colors=template_palette(primary,pale,tones)
        page=cls.__new__(cls)
        page.theme=colors
        page.chart_font=chart_font
        page.colors={**C,'blue':colors['band'][1:],'pale_blue':colors['pale'][1:],
                     'ink':colors['body'][1:],'red':colors['emphasis'][1:],
                     'white':colors['band_text'][1:],'pale_gray':colors['summary'][1:],
                     'divider':colors['divider'][1:]}
        page.profile={**PROFILE,'colors':page.colors}
        page.slide=slide
        page.source=source
        deck=slide.part.package.main_document_part.presentation
        page.content_limits=(deck.slide_width.pt,min([deck.slide_height.pt]+[b[1] for b in (source_box,summary_box) if b]))
        page.summary_box=summary_box
        page.plan=dict(source=source,read=read,focus=list(focus),originals=[],theme=colors,tones=dict(tones or {}),theme_roles={})
        page.spec=dict(structure=structure,objects=[],claims=[])
        page.plan.update(structure=structure,claims=page.spec['claims'])
        page.lead=None if lead is None else page.text('heading',lead,*heading_box)
        if source and source_box is not None:page.text('source',source,*source_box)
        return page



    def __init__(self, slide, spec, lead, source, notes, plan, *, portable=False):
        self.plan=plan
        self.chart_font=None if portable else PROFILE['font']['ea']
        self.slide, self.spec = slide,spec
        self.reg(slide.shapes[0],'header')
        if lead is None:
            spec['omit_heading']=True
        self.lead = None if lead is None else self.text('heading',lead,37.7,75.95,890)
        self.source = source
        if source:
            # Portable pages reserve six points of bleed. Protected originals keep their own edge.
            if portable:
                self.text('source',source,27,512.3,906,rule_exceptions={'source_bottom_pt':{
                    'value':534.0,'reason':'通用版页脚预留 6 pt 投影裁边',
                    'authorization':'内置 portable 版式，见 references/authoring.md 通用页脚'}})
            else:
                self.text('source',source,27,518.3,906)
        if notes:
            _speaker_notes(slide,notes)

    def reg(self, a, role, **kw):
        if role in FIXED_LABELS or role in ('flow_arrow','gradient_label','flow_node'):
            if a._element.xpath('./p:spPr/a:solidFill | ./p:spPr/a:gradFill'):
                if block_shadow(a) is not None:
                    self.plan.setdefault('block_shadows',[]).append(a.shape_id)
        if self.theme and role in {'heading','group','subheading','main_column_heading','local_result',
                                   'structural_output','dark_capsule','pale_label','pale_long_label','dark_label',
                                   'flow_arrow','leader','connector','result','summary_label','frame','divider','source',
                                   'body','short_body','left_single','left_multiline','independent_condition','figure_title'}:
            self.plan['theme_roles'][str(a.shape_id)]=role
        self.spec['objects'].append(dict(shape_id=a.shape_id,role=role,**kw))
        return a

    def data(self, shape):
        """Register an editable native chart or table created on this template page."""
        if not self.theme or not (shape.has_table or shape.has_chart) or not any(
                s._element is shape._element for s in self.slide.shapes):
            raise ValueError('p.data 仅登记本页新建的原生图表或表格')
        return self.reg(shape,'chart' if shape.has_chart else 'table')

    def retain(self, shape):
        """纳入当前页要保留的原生证据对象。保持既有样式，仍核对文字、位置和数据。"""
        if not self.theme or not any(s._element is shape._element for s in self.slide.shapes):
            raise ValueError('只能纳入当前自带模板正文页上已有的对象')
        if shape.has_table:role='table'
        elif shape.has_chart:role='chart'
        elif shape._element.tag.endswith('}pic'):role='picture'
        elif shape.has_text_frame and shape.text.strip():role='retained_text'
        else:raise ValueError('保留对象须为有内容的文字、表格、图表或图片')
        if any(item.get('shape_id')==shape.shape_id for item in self.spec['objects']):
            raise ValueError('已登记的对象不重复纳入')
        return self.reg(shape,role)

    def claim(self, *items, claim=None, source=None):
        if claim is None and self.lead is None:
            raise ValueError('省略总述后请用 claim 指向实际判断对象')
        self.spec['claims'].append(dict(claim_id=(self.lead if claim is None else claim).shape_id,
            evidence_ids=[i.shape_id for i in items],source=source or self.source))

    def tag(self,purpose,role,*args,**kwargs):
        # Preserve a component's explicit semantic role when supplied.
        item=self.text(role,*args,**kwargs)
        if role in ('dark_label','pale_label','pale_long_label','dark_capsule'):
            self.plan.setdefault('purposes',{})[str(item.shape_id)]=[purpose,role]
        return item

    def text(self, role, value, x,y,w,h=None, *, center=False, marker=None, parent=None,
             oval=False, highlight=(), bold_prefix=None, balance=True, **kw):
        if role in ('body','short_body'):
            if isinstance(value,(tuple,list)):
                value='\n'.join(value)
            value=value.replace('\r\n','\n').replace('\r','\n').replace('\n','\v')
            if '\v' in value:
                balance=False
        if not isinstance(value,str) or not value.strip() or '\n' in value:
            raise ValueError(f'{role} 需要非空文本，正文可分行')
        auto_body_height = h is None and role in ('body','short_body')
        fixed = role in FIXED_LABELS
        if parent is not None:
            kw['title_id'] = parent.shape_id
            parent_role = next(o['role'] for o in self.spec['objects'] if o['shape_id']==parent.shape_id)
            if parent_role in FIXED_LABELS:
                marker = marker or 'Ø'
            if parent_role=='subheading':
                marker = marker or 'n'
            peers = [o for o in self.spec['objects'] if o.get('title_id')==parent.shape_id and o['role']=='body']
            if peers and role=='body':
                kw.setdefault('peer_group','peers_'+str(parent.shape_id))
                for o in peers:
                    o.setdefault('peer_group',kw['peer_group'])
        elif role == 'body':
            kw.setdefault('body_usage','independent')
        if role == 'independent_condition':
            marker = 'Ø'
            kw['bullet_hang_pt']=22.5
        if role=='heading':
            marker = 'Ø'
            kw['bullet_hang_pt']=27
        if marker:
            kw.update(bullet=marker,bullet_font='Wingdings')
        # Only this legacy role has no prescribed line spacing. Persist it in the contract too.
        if role=='short_body' and 'line_spacing' not in kw:
            kw['line_spacing']=self.profile['text'][role].get('line_spacing') or 1.2
        _,style = read_role(dict(role=role,**kw),self.profile)
        if self.theme:
            token={'dark_capsule':'band_text','dark_label':'band_text','pale_label':'pale_text','pale_long_label':'pale_text','source':'source',
                   'summary_label':'summary_text','heading':'heading','group':'heading',
                   'subheading':'heading','main_column_heading':'heading','local_result':'heading',
                   'structural_output':'heading'}.get(role)
            if token:style['text_rgb']=self.theme[token][1:]
        size = style['font_pt']
        if role in ('result','local_result') and isinstance(value,str):
            from evidence_parts import width_hint
            width_hint('读数及单位',value,w-14.4,size,style['bold'])
        if fixed:
            h = h or {'dark_label':42,'summary_label':46}.get(role,36)
            if role in ('dark_capsule','pale_label'):
                from evidence_parts import _text_span
                if oval or w<=h or not value.strip() or '\n' in value:
                    raise ValueError("圆端签请用单行短词并留出两端半圆")
                if role=='dark_capsule':
                    from native_style import check_stage_title
                    check_stage_title(value,size)
                    if _text_span(value,size,True)+h>w:raise ValueError("请给深色圆端签留足宽度")
            kw.update(height_pt=h,geometry='ellipse' if oval else 'rect')
            if role=='summary_label':
                kw['position_pt']={'y':y}
            kind = MSO_SHAPE.OVAL if oval else MSO_SHAPE.RECTANGLE
            if role in ('dark_capsule','pale_label'):
                kind = MSO_SHAPE.ROUNDED_RECTANGLE
                kw.update(geometry='roundRect',capsule=True)
            a = self.slide.shapes.add_shape(kind,*map(Pt,(x,y,w,h)))
            if role in ('dark_capsule','pale_label'):
                a.adjustments[0]=0.5
            if role=='pale_label':
                # Keep evidence frames unchanged. Tint the outline toward the theme ink.
                light,ink=(bytes.fromhex(self.colors[k]) for k in ('divider','blue'))
                paint(a,None,bytes(round(.82*l+.18*d) for l,d in zip(light,ink)).hex().upper())
            else:
                paint(a,self.colors[PROFILE['label_fills'][role]])
        else:
            kw['native_textbox'] = True
            h = h or 7.2+size*1.21*style['line_spacing']
            a = self.slide.shapes.add_textbox(*map(Pt,(x,y,w,h)))
        a.name = role+'_'+str(a.shape_id)
        tf = a.text_frame
        tf.word_wrap = True
        tf.auto_size = MSO_AUTO_SIZE.NONE if fixed else MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE if fixed else MSO_ANCHOR.TOP
        tf.margin_left=tf.margin_right=Pt(0 if fixed else 7.2)
        tf.margin_top=tf.margin_bottom=Pt(0 if fixed else 3.6)
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER if center or fixed else PP_ALIGN.LEFT
        p.line_spacing = float(style['line_spacing'])
        p.space_after=p.space_before=Pt(0)
        pp = p._p.get_or_add_pPr()
        bullet = style.get('bullet')
        if bullet and bullet!='none':
            hang = 27 if role=='heading' else 22.5
            pp.set('marL',str(Pt(hang)))
            pp.set('indent',str(-Pt(hang)))
            for tag,key,v in [('buFont','typeface','Wingdings'),('buChar','char',bullet)]:
                el=OxmlElement('a:'+tag)
                el.set(key,v)
                pp.append(el)
        else:
            pp.append(OxmlElement('a:buNone'))
        supers='⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻'
        subs='₀₁₂₃₄₅₆₇₈₉₊₋'
        from itertools import groupby
        def run_style(c):
            if c=='\v':
                return 'break'
            return 30000 if c in supers else -25000 if c in subs else 0
        marked=set()
        colors={}
        # Preserve the visible Unicode span for authoring, but store the actual
        # editable run text in the layout plan. Baseline shifts are tracked below.
        flatten=str.maketrans(supers+subs,'0123456789+−'*2)
        def emphasis(token,start,color,first=False):
            raw=token.translate(flatten)
            prior=value[:start].translate(flatten).replace('\v','')
            occurrence=prior.count(raw)+1
            span=dict(text=raw,text_rgb=color,bold=True)
            if first or occurrence!=1:span['occurrence']=occurrence
            kw.setdefault('emphasis_runs',[]).append(span)
        if highlight is None:highlight=()
        if isinstance(highlight,str):
            highlight=(highlight,)
        for token in highlight:
            if role not in ('body','short_body','local_result'):
                raise ValueError(f'{role} 保留角色样式。局部重点用 body、short_body 或 local_result 的 highlight。')
            if not isinstance(token,str) or not token.strip() or '\v' in token or value.count(token)!=1:
                raise ValueError(f'重点 {token!r} 应为同一段中唯一的连续原文，检查空格、符号及重复出现。')
            start=value.index(token)
            indices=range(start,start+len(token))
            if marked.intersection(indices):
                raise ValueError('Overlapping highlights')
            rgb=highlight[token] if isinstance(highlight,dict) else self.colors['red']
            if not isinstance(rgb,str) or len(rgb)!=6 or any(c not in '0123456789abcdefABCDEF' for c in rgb):
                raise ValueError('使用六位 RGB 颜色')
            marked.update(indices)
            colors.update(dict.fromkeys(indices,rgb.upper()))
            emphasis(token,start,rgb.upper())
        prefix_len=0
        if bold_prefix is not None:
            if (role not in ('body','short_body') or not isinstance(bold_prefix,str)
                or not bold_prefix.strip() or not value.startswith(bold_prefix)
                or '\v' in bold_prefix
                or marked.intersection(range(len(bold_prefix)))):
                raise ValueError('Expected a non-overlapping plain body prefix')
            prefix_len=len(bold_prefix)
            emphasis(bold_prefix,0,style['text_rgb'],True)
        cuts=()
        if balance and role in ('body','short_body') and not style['bold']:
            net=w-14.4-(22.5 if bullet and bullet!='none' else 0)
            cuts=paragraph_cuts(value,net,size,marked,prefix_len)
            if '\v' in value or len(value)>27 and not cuts:
                from evidence_parts import _text_span
                import sys
                parts=value.splitlines()
                for lineno,part in enumerate(parts,1):
                    available=net*(1 if len(parts)>1 else 2)
                    if _text_span(part,size)>available+1:
                        which=f'指定第 {lineno} 行可能再折行' if len(parts)>1 else '正文预计超过两行'
                        print(f'{a.name} {which}。请核单行净宽 {net:.1f} pt、单位和下一对象位置。{part[:42]}',file=sys.stderr)
        def key(z):
            i,c=z
            return run_style(c),colors.get(i),i<prefix_len,sum(i>=cut for cut in cuts)
        inserted=0
        for (shift,accent,prefix,second),chunk in groupby(enumerate(value),key):
            if second>inserted:
                p.add_line_break()
                inserted=second
            chars=(c for _,c in chunk)
            if shift=='break':
                p.add_line_break()
                continue
            r=p.add_run()
            r.text=''.join(chars).translate(flatten)
            r.font.size=Pt(size)
            r.font.bold=True if accent or prefix else style['bold']
            r.font.color.rgb=RGBColor.from_string(accent or style['text_rgb'])
            fonts(r)
            if shift:
                r._r.get_or_add_rPr().set('baseline',str(shift))
                kw.setdefault('baseline_runs',[]).append(dict(text=r.text,baseline=shift))
        # On custom slides the PDF reader verifies glyphs inside the native box.
        # Include author breaks and breaks introduced by the balancing pass.
        if auto_body_height and '\v' in p.text:
            a.height=Pt(7.2+size*1.21*style['line_spacing']*(1+p.text.count('\v')))
        value=p.text.replace('\v','')
        self.plan.setdefault('text_styles',{})[str(a.shape_id)]=[
            size,style['bold'],style['line_spacing'],[bullet,str(Pt(hang))] if bullet and bullet!='none' else None]
        return self.reg(a,role,text=value,**kw)

    @property
    def line_color(self):
        return self.theme['line'][1:] if self.theme else C['blue']

    def area(self, *, summary=False):
        """Initial content box in points, allowing for heading wraps and footer."""
        if self.theme:
            raise ValueError('自带模板请按实际可用区给 grid 传入矩形')
        top=76
        if self.lead is not None:
            from math import ceil
            from evidence_parts import _text_span
            lead=self.lead
            size=lead.text_frame.paragraphs[0].runs[0].font.size.pt
            lines=sum(max(1,ceil(_text_span(t,size,True)/(lead.width.pt-43)))
                      for t in lead.text.splitlines())
            top=max(126+38*(lines-1),lead.top.pt+lead.height.pt+7)
        bottom=451 if summary else 501
        if bottom<=top:
            raise ValueError('总述超出版心')
        return 34,top,892,bottom-top

    def panel(self,title,x,y,w,h):
        """Full-width dark title and the native outline. Put content below y+48."""
        f=self.frame(x,y,w,h)
        label=self.text('dark_label',title,x,y,w,42)
        self.plan.setdefault('purposes',{})[str(label.shape_id)]=['section','dark_label']
        self.plan.setdefault('section_frames',[]).append([f.shape_id,label.shape_id])
        return f,label

    def frame(self,x,y,w,h):
        a=self.slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,*map(Pt,(x,y,w,h)))
        paint(a,None,self.theme['frame'][1:] if self.theme else C['divider'])
        return self.reg(a,'frame')

    def bottom(self,frame,*items):
        """Register the last body / left_single / left_multiline box in each column."""
        d=next(o for o in self.spec['objects'] if o['shape_id']==frame.shape_id)
        d['bottom_text_ids']=[a.shape_id for a in items]
        import math,sys
        from evidence_parts import _text_span
        for a in items:
            if not a.has_text_frame:continue
            para=a.text_frame.paragraphs[0]
            if not para.runs:continue
            sz=para.runs[0].font.size
            size=sz.pt if sz else 18
            spacing=para.line_spacing
            pitch=spacing.pt if hasattr(spacing,'pt') else size*1.21*(spacing or 1)
            net=a.width.pt-14.4-(22.5 if a._element.xpath('.//a:buChar') else 0)
            lines=sum(max(1,math.ceil(_text_span(t,size)/max(net,1))) for t in a.text.splitlines())
            clearance=frame.top.pt+frame.height.pt-a.top.pt-lines*pitch-7.2
            if clearance<0:
                print(f'外框 {frame.shape_id} 末项 {a.shape_id} 预计 {lines} 行，框底余量 {clearance:.1f} pt。核对末行或扩高外框。',file=sys.stderr)

    def arrow(self,x,y,w,h,down=False,*,compare=False):
        if compare and down:
            raise ValueError('横向比较箭头和向下时序箭头不能混用')
        kind=MSO_SHAPE.LEFT_RIGHT_ARROW if compare else MSO_SHAPE.DOWN_ARROW if down else MSO_SHAPE.RIGHT_ARROW
        a=self.slide.shapes.add_shape(kind,*map(Pt,(x,y,w,h)))
        paint(a,self.line_color)
        return self.reg(a,'flow_arrow',geometry='leftRightArrow' if compare else 'downArrow' if down else 'rightArrow')

    def picture(self,path,x,y,w,h,*,original=None,panel=None):
        """A full original is compared byte for byte. Identify a selected panel explicitly."""
        if panel and (original is None or not isinstance(panel,str) or not panel.strip()):
            raise ValueError('A panel needs its full original and a scope description')
        a=self.slide.shapes.add_picture(str(path),*map(Pt,contain(path,x,y,w,h)))
        path=Path(path)
        ref=str(Path(original or path).resolve())
        if original or ref in self.plan['originals']:
            if ref not in self.plan['originals']:
                self.plan['originals'].append(ref)
            self.plan.setdefault('images',[]).append(dict(shape_id=a.shape_id,original=ref,
                original_sha256=sha256(Path(ref).read_bytes()).hexdigest(),
                embedded_sha256=sha256(path.read_bytes()).hexdigest(),panel=panel))
        return self.reg(a,'picture')

    def finding(self,value,x,y,w,*,highlight=()):
        '''Left-aligned native finding. Keep the bullet in body ink even for initial emphasis.'''
        a=self.text('body',value,x,y,w,marker='Ø',bullet_hang_pt=22.5,highlight=highlight)
        pp=a.text_frame.paragraphs[0]._p.get_or_add_pPr()
        clr=OxmlElement('a:buClr')
        rgb=OxmlElement('a:srgbClr')
        rgb.set('val',self.colors['ink'])
        clr.append(rgb)
        pp.insert(pp.index(pp.find(qn('a:buFont'))),clr)
        return a

    def summary(self,value):
        if self.summary_box is None:raise ValueError('先按实际页脚预留 summary_box=(x,y,w)')
        return self.text('summary_label',value,*self.summary_box,46)

    def table(self,rows,x,y,widths,height,*,emphasize=(),header=True,header_groups=()):
        """原生表，宽高单位 pt。emphasize=[('对象名','栏名')] 按表头与首列查找。重名时给 (行号,列号,'格内原值')，从 1 起含表头。"""
        if not rows or not widths or min(widths)<=0 or height<=0 or any(len(r)!=len(widths) for r in rows):
            raise ValueError('Use rectangular rows and positive column widths and height')
        # Keep one semantic header row and every original column addressable.
        shaded=set()
        if header_groups:
            if (not header or len(header_groups)<2 or any(type(n)!=int or n<1 for n in header_groups)
                    or sum(header_groups)!=len(widths)):
                raise ValueError('header_groups 按连续列数分组，至少两组，合计须覆盖全部表头')
            start=1
            for k,count in enumerate(header_groups):
                if k%2:shaded.update(range(start,start+count))
                start+=count
        emphasize=list(emphasize)
        marks=_cell_marks(rows,emphasize,header=header)
        unchecked=[pair for pair in emphasize if len(pair)==2 and type(pair[0])==int]
        emphasize=marks
        from evidence_parts import _text_span
        import math,sys
        if unchecked and header:
            actual=['表头「'+str(rows[0][j-1])+'」' if i==1 else
                    f'{rows[i-1][0]} × {rows[0][j-1]} = {rows[i-1][j-1]}' for i,j in unchecked]
            print('按序号标红（含表头）'+'、'.join(actual)+'。核对行列，优先按名称定位或附原值。',file=sys.stderr)
        for i,row in enumerate(rows,1):
            size=20 if header and i==1 else 18
            cost=[sum(max(1,math.ceil(_text_span(t,size,header and i==1 or (i,j) in emphasize)/max(1,widths[j-1]-6)))
                      for t in str(value).splitlines()) for j,value in enumerate(row,1)]
            if max(cost)*size*1.2+2>height/len(rows)+1:
                print(f'表格第{i}行第{cost.index(max(cost))+1}列预计 {max(cost)} 行，核实行高和单位折行。',file=sys.stderr)
        a=self.slide.shapes.add_table(len(rows),len(widths),*map(Pt,(x,y,sum(widths),height)))
        self.plan.setdefault('table_marks',{})[str(a.shape_id)]=dict(
            header=header, color=self.colors['red'],
            cells=[[i,j,parts] for (i,j),parts in emphasize.items()])
        tbl=a.table
        tbl.first_row=False
        tbl.horz_banding=False
        for j,width in enumerate(widths):
            tbl.columns[j].width=Pt(width)
        for i,row in enumerate(rows,1):
            for j,value in enumerate(row,1):
                cell=tbl.cell(i-1,j-1)
                if i==1 and j in shaded:
                    cell.fill.solid()
                    cell.fill.fore_color.rgb=RGBColor.from_string(self.colors['pale_blue'])
                else:
                    cell.fill.background()
                cell.margin_left=cell.margin_right=Pt(3)
                cell.margin_top=cell.margin_bottom=Pt(1)
                cell.vertical_anchor=MSO_ANCHOR.MIDDLE
                para=cell.text_frame.paragraphs[0]
                para.alignment=PP_ALIGN.CENTER
                para.space_before=para.space_after=Pt(0)
                para.line_spacing=1.0
                for token,red in emphasize.get((i,j),[(str(value),False)]):
                    r=para.add_run()
                    r.text=token
                    fonts(r)
                    r.font.size=Pt(20 if header and i==1 else 18)
                    r.font.bold=bool(header and i==1 or red)
                    r.font.color.rgb=RGBColor.from_string(self.colors['red'] if red else self.colors['ink'])
                pr=cell._tc.get_or_add_tcPr()
                for edge in 'BTRL':
                    ln=OxmlElement('a:ln'+edge)
                    ln.set('w',str(Pt(1)))
                    fill=OxmlElement('a:solidFill')
                    col=OxmlElement('a:srgbClr')
                    col.set('val',self.colors['ink'])
                    fill.append(col)
                    ln.append(fill)
                    pr.insert(0,ln)
        top=y
        for i,row in enumerate(rows,1):
            left=x
            for j,value in enumerate(row,1):
                if str(value).strip():
                    runs=emphasize.get((i,j),[])
                    self.expect(str(value),(left,top,widths[j-1],height/len(rows)),
                                f'table {a.shape_id} row {i} col {j}',len(runs)==1)
                    if len(runs)>1:
                        self.plan['regions'][-1]['cell_runs']=[
                            dict(text=t,color=self.colors['red' if red else 'ink'],bold=bool(red or header and i==1))
                            for t,red in runs]
                left+=widths[j-1]
            top+=height/len(rows)
        return self.reg(a,'table',table_header_rows=[1] if header else [],
                        **({'table_filled_rows':[1]} if shaded else {}))

    def expect(self, text, box, label, red=False):
        # Preserve intended location independently of the eventual PDF reading order.
        entry=dict(text=text,box=list(box),label=label)
        if red:
            entry['color']=self.colors['red']
        self.plan.setdefault('regions',[]).append(entry)
