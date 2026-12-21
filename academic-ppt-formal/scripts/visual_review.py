"""Review real WPS pages and retain a side-by-side comparison on a second pass."""
from hashlib import sha256
from pathlib import Path
from difflib import SequenceMatcher
import json
import re
from pptx import Presentation

def _flat(t):
    return re.sub(r'[\s，。；、：（）,.:%()°]','',t.lower())

def _features(slide, area):
    cells, body, plots, images = [],[],[],[]
    for shape in slide.shapes:
        if shape.has_chart:
            plots.append(round(shape.width*shape.height/area,3))
        elif shape.has_table:
            cells.append([[c.text for c in row.cells] for row in shape.table.rows])
        elif shape.has_text_frame and shape.text.strip():
            body.append(shape.text.strip())
        elif shape.shape_type==13:
            images.append(round(shape.width*shape.height/area,3))
    return body,cells,plots,images

def _short_lines(page,slide):
    """Match real rendered lines back to one native text frame. Ignore precise labels and titles."""
    doc=page.get_text('dict',flags=0)
    lines=[]
    for b in doc['blocks']:
        for line in b.get('lines',[]):
            if abs(line.get('dir',[1,0])[1])>.01:continue
            x,y,r,d=line['bbox']
            s=''.join(j['text'] for j in line['spans']).strip()
            if s:lines.append(((x+r)/2,(y+d)/2,x,r,s))
    # WPS dimensions in PDF points. Other export scales skip this optional check.
    for shape in slide.shapes:
        if not shape.has_text_frame or len(_flat(shape.text))<14:continue
        l,t,w,h=[v/12700 for v in (shape.left,shape.top,shape.width,shape.height)]
        found=sorted((cy,x,r,s) for cx,cy,x,r,s in lines if l<=cx<=l+w and t<=cy<=t+h)
        if len(found)<2:continue
        for prev,curr in zip(found,found[1:]):
            if curr[0]-prev[0]<6:continue
            num=re.search(r'[-+−]?\d+(?:\.\d+)?$',prev[3])
            unit=re.match(r'(?:ppm|ppb|mAh|Wh|kWh|kPa|MPa|mol|kg|mm|cm|mL|ms|mV|kHz|Hz|[μuµmMk]?Ω|[A-Za-z]|[%％‰℃]|°[CF]?|个百分点)(?![A-Za-z])',curr[3])
            if num and unit and num[0]+unit[0] in re.sub(r'\s+','',shape.text):
                yield f'数值「{num[0]}」与「{unit[0]}」被分到两行。精简前文，或把量和单位一起放到下行。'
                break
        last=found[-1][3]
        if not re.fullmatch(r'[\u4e00-\u9fff]{1,3}[。，？！、；：]?',last):continue
        if _flat(last) and _flat(shape.text).endswith(_flat(last)) and found[-1][0]-found[-2][0]>6 and found[-2][2]-found[-2][1]>.48*w:
            yield f'「{shape.text.strip()[:12]}…」末行只剩「{last}」。缩短前文或把完整短语移到下一行，保留原字号。'


def _weight(slide,body,cells,plots,images):
    # Visual prompts never change a slide or override deliverability.
    def values(t):
        return set(re.findall(r'(?<![\d.])[-−+]?(?:\d+\.\d+|\d{2,})(?:%|°)?(?![\d.])',t))
    paragraphs=[]
    stamps=[]
    data_labels=set()
    for shape in slide.shapes:
        if shape.has_text_frame and shape.text.strip():
            s=shape.text.strip()
            if shape.top.pt>510 or shape.top.pt<104:continue
            if shape._element.xpath('./p:spPr/a:solidFill | ./p:spPr/a:gradFill'):
                stamps.append(s)
            else:
                paragraphs.append(s)
        if shape.has_chart:
            from lxml import etree as ET
            root=ET.fromstring(shape.chart.part.blob)
            if root.find('.//{*}dLbls') is None:continue
            for n in root.findall('.//{*}ser/{*}val/{*}numRef/{*}numCache/{*}pt/{*}v'):
                if n.text:data_labels.update(values(n.text))
    for table in cells:
        for row in table[1:]:
            for s in row[1:]:data_labels.update(values(s))
    repeats=set()
    for para in paragraphs:
        repeats.update(values(para)&data_labels)
    notes=[]
    if len(repeats)>=3:
        notes.append('图表中的 '+ '、'.join(sorted(repeats)[:4])+' 又出现在正文。检查能否只保留改变解读的一项或量纲解释。')
    if (plots or images) and len(stamps)>=4 and len(paragraphs)>=4:
        notes.append('图旁有多个实底标题和说明。试撤掉次级题签，让文字直接跟随对应的曲线或原图序号。')
    if len(paragraphs)>=5 and len(''.join(paragraphs))>125 and plots and sum(plots)<.27:
        notes.append('正文分散且图幅偏小。合并同一条件，先给主图连续区域，把过程说明留给讲稿。')
    return dict(paragraphs=len(paragraphs),labels=len(stamps),repeated=sorted(repeats),notes=notes)


def label_gaps(page,slide):
    """Check native bar labels against the actual chart region. Never infer a label from dossier text."""
    from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
    import re
    from lxml import etree as ET
    for shape in slide.shapes:
        if not shape.has_chart:continue
        chart=ET.fromstring(shape.chart.part.blob)
        plot=chart.find('.//{*}barChart')
        if plot is None:continue
        left,top,width,height=[v/12700 for v in (shape.left,shape.top,shape.width,shape.height)]
        content=' '.join(w[4] for w in page.get_text('words') if left<=(w[0]+w[2])/2<=left+width and top<=(w[1]+w[3])/2<=top+height)
        shown=set();counts={}
        for match in re.finditer(r'(?<![.\d])[-+−]?(?:\d+\.\d+|\d+)(?![\d.])',content):
            num=Decimal(match[0].replace('−','-'))
            shown.add(num)
            counts[num]=counts.get(num,0)+1
        # Conditional number formats can erase minus signs on an exported axis.
        # Diagnose repeated positive ticks rather than guessing from bar positions.
        for ax in chart.findall('.//{*}valAx'):
            def attribute(path):
                tag=ax.find(path)
                return tag.get('val') if tag is not None else None
            lo,hi,inc=[attribute(t) for t in ('./{*}scaling/{*}min','./{*}scaling/{*}max','./{*}majorUnit')]
            if not all((lo,hi,inc)):continue
            try:
                lo,hi,inc=map(Decimal,(lo,hi,inc))
                if not lo<0<hi or inc<=0 or (hi-lo)/inc>80:continue
                # Read floating step sizes with the same precision as a visible tick.
                mirrored=[]
                for i in range(int((hi-lo)/inc)+1):
                    tick=round(lo+inc*i,10)
                    if tick<0 and -tick<=hi and counts.get(-tick,0)>=2 and not counts.get(tick):
                        mirrored.append(str(tick.normalize()) if tick>-1 else format(tick.normalize(),'f'))
                if len(mirrored)>=2:
                    yield dict(shape=shape.shape_id,expected=len(mirrored),missing=mirrored,
                               message='负轴刻度可能丢失负号，正刻度重复。核对 '+ '、'.join(mirrored[:5])+'。改用普通刻度格式后重导，勿套条件数字格式。')
            except (InvalidOperation,ValueError,ArithmeticError):continue
        expected={}
        for ser in plot.findall('./{*}ser'):
            order=[ser.find('./{*}dLbls'),plot.find('./{*}dLbls')]
            data=ser.find('./{*}val/{*}numRef/{*}numCache')
            if data is None:continue
            for pt in data.findall('./{*}pt'):
                idx=pt.get('idx')
                refs=[]
                for group in order:
                    if group is None:continue
                    refs.extend(obj for obj in group.findall('./{*}dLbl') if obj.find('./{*}idx') is not None and obj.find('./{*}idx').get('val')==idx)
                    refs.append(group)
                def setting(key,attr='val',fallback=None):
                    for obj in refs:
                        child=obj.find('./{*}'+key)
                        if child is not None:return child.get(attr,fallback)
                    return fallback
                if setting('showVal') not in ('1','true') or setting('delete') in ('1','true'):continue
                if any(obj.find('./{*}tx') is not None for obj in refs):continue
                code=setting('numFmt','formatCode',data.findtext('./{*}formatCode') or '')
                if not re.fullmatch(r'[+\-−]?0(?:\.0+)?(?:;[+\-−]?0(?:\.0+)?){0,2}',code):continue
                try:
                    value=Decimal(pt.findtext('./{*}v'))
                    parts=code.split(';')
                    frag=parts[2] if not value and len(parts)>2 else parts[1] if value<0 and len(parts)>1 else parts[0]
                    step=Decimal(1).scaleb(-len(frag.partition('.')[2]))
                    target=value.quantize(step,rounding=ROUND_HALF_UP)
                except (InvalidOperation,ValueError,TypeError):continue
                if target:expected[target]=format(target,'f')
        lost=[label for value,label in expected.items() if value not in shown]
        if lost:
            yield dict(shape=shape.shape_id,expected=len(expected),missing=lost,
                       message='图框内未提取到原生条形或柱形标签 '+ '、'.join(lost[:6])+'。放大核对。若目标软件漏画单点标注，优先改成整系列统一标注并重导。')



def xy_label_review(page,slide):
    """Check complete native XY values against exported numeric text, including tick collisions."""
    from decimal import Decimal, ROUND_HALF_UP, InvalidOperation
    from lxml import etree as ET
    from collections import Counter
    for shape in slide.shapes:
        if not shape.has_chart:continue
        root=ET.fromstring(shape.chart.part.blob)
        plot=root.find('.//{*}scatterChart')
        if plot is None or len(plot.findall('{*}ser'))!=1:continue
        labels=plot.find('{*}dLbls')
        if labels is None:continue
        show=labels.find('{*}showVal');fmt=labels.find('{*}numFmt')
        if show is None or show.get('val')!='1' or fmt is None:continue
        code=fmt.get('formatCode','')
        if not re.fullmatch(r'0(?:\.0{1,4})?',code):continue
        digits=len(code.partition('.')[2])
        try:
            expected=Counter(format(Decimal(v.text).quantize(Decimal(1).scaleb(-digits),rounding=ROUND_HALF_UP),'f')
                    for v in plot.findall('{*}ser/{*}yVal/{*}numRef/{*}numCache/{*}pt/{*}v') if v.text)
        except InvalidOperation:continue
        x,y,w,h=(v/12700 for v in (shape.left,shape.top,shape.width,shape.height))
        spans=[]
        for b in page.get_text('dict',flags=0)['blocks']:
            for line in b.get('lines',[]):
                for run in line['spans']:
                    raw=run['text'].strip().replace('−','-')
                    l,t,r,bottom=run['bbox']
                    if x<=(l+r)/2<=x+w and y<=(t+bottom)/2<=y+h and re.fullmatch(r'[+−-]?\d+(?:\.\d+)?',raw):
                        spans.append((raw,l,t,r,bottom))
        missing=expected-Counter(k[0] for k in spans)
        if missing:
            yield {'kind':'review_xy_values','shape_id':shape.shape_id,'check':'未在折线区域提取到 '+ '、'.join(list(missing)[:5])+'。核对显示精度、漏标和裁切，必要时关闭标值后保留关键读数。'}
        for i,(v,l,t,r,b) in enumerate(spans):
            if v not in expected:continue
            for j,(u,x1,y1,x2,y2) in enumerate(spans):
                if i==j or v==u:continue
                if min(r,x2)-max(l,x1)>2.5 and min(b,y2)-max(t,y1)>.6*min(b-t,y2-y1):
                    yield {'kind':'overlap_xy_value','shape_id':shape.shape_id,'values':[v,u],
                           'fix':'折线数值与其他数字在实排重叠。关闭 point_digits 或 paired_picture 的 show_values，保留必要的首尾读数。'}
                    break



def color_checks(pres,visible):
    """Consecutive charts that apparently transferred a grey reference to a different bar.
    Read the actual category index in OOXML, which can reverse the visible ordering.
    """
    from lxml import etree as ET
    seen={};warnings={}
    for n in visible:
        current=[]
        for sh in pres.slides[n-1].shapes:
            if not sh.has_chart:continue
            root=ET.fromstring(sh.chart.part.blob)
            series=root.findall('.//{*}barChart/{*}ser')
            if len(series)!=1:continue
            ser=series[0]
            labels={q.get('idx'):q.findtext('{*}v') for q in ser.findall('{*}cat//{*}pt') if q.findtext('{*}v')}
            if len(set(labels.values()))!=len(labels) or len(labels)<3:continue
            muted=set()
            for q in ser.findall('{*}dPt'):
                idx=q.find('{*}idx')
                fill=q.find('{*}spPr/{*}solidFill/{*}srgbClr')
                if idx is None or fill is None:continue
                rgb=fill.get('val','')
                if not re.fullmatch('[0-9A-Fa-f]{6}',rgb):continue
                values=bytes.fromhex(rgb)
                if max(values)-min(values)<=36 and min(values)>75 and max(values)<230:
                    muted.add(labels.get(idx.get('val')))
            muted.discard(None)
            if muted and len(muted)<len(labels):
                current.append((set(labels.values()),muted))
        for labels,grey in current:
            for other,old in seen.get(n-1,[]):
                common=labels&other
                lost=common&(old-grey)
                moved=grey-old
                if len(common)>=3 and lost and moved and not (old & grey):
                    msg='上一页灰色的'+ '、'.join(sorted(lost)[:3])+'已换色，当前灰色改为'+ '、'.join(sorted(moved)[:3])+'。核对参照及横条反序，按类别名赋色。'
                    if msg not in warnings.setdefault(str(n),[]):warnings[str(n)].append(msg)
        seen[n]=current
    return warnings





def pair_hints(slide):
    """只查同页可定位的配对冲突，不从视觉提示给出科研结论。"""
    from lxml import etree as ET
    clean=lambda t:re.sub(r'\s+','',str(t))
    shapes=list(slide.shapes)
    texts=[(s,clean(s.text)) for s in shapes if s.has_text_frame and s.text.strip()]
    lead=' '.join(t for s,t in texts if s.name.startswith('heading_'))
    if not lead:return []
    result=[]
    for pic in shapes:
        if pic.shape_type!=13 or pic.width.pt<150 or pic.height.pt<120:continue
        notes=[(s,t) for s,t in texts if s.left.pt>=pic.left.pt+pic.width.pt-4 and pic.top.pt-10<s.top.pt<pic.top.pt+pic.height.pt]
        if any(re.search('首行|第一行|顶行',t) and re.search('末行|底行|最后一行',t) and
               any(re.search('中间|第二行|第二、三行',b) for r,b in notes if r.top>s.top) for s,t in notes):
            result.append('右侧先讲首尾再回到中间。按图中出现的顺序对齐，分区明确时可用 figure_rows。')
            break
    rank=bool(re.search('最[高低大小少多]|最集中|最分散',lead))
    panels=[]
    for sh in shapes:
        if not sh.has_chart:continue
        root=ET.fromstring(sh.chart.part.blob)
        series=root.findall('.//{*}barChart/{*}ser')
        if not series:continue
        ser=series[0]
        labels={q.get('idx'):clean(q.findtext('{*}v')) for q in ser.findall('{*}cat//{*}pt') if q.findtext('{*}v')}
        if len(labels)<2 or len(set(labels.values()))!=len(labels):continue
        if len(series)>1:
            if rank and len(labels)>=4:
                result.append('比较极值时，判断要找的是每一簇内的高低，还是每种颜色各自的最高或最低。后一种按指标分图，各图就近标出赢家与最近对手。')
            continue
        colors={}
        for q in ser.findall('{*}dPt'):
            idx=q.find('{*}idx')
            rgb=q.find('{*}spPr/{*}solidFill/{*}srgbClr')
            if idx is not None and rgb is not None and idx.get('val') in labels and rgb.get('val'):
                colors[labels[idx.get('val')]]=rgb.get('val')
        below=[t for s,t in texts if sh.left<s.left+s.width/2<sh.left+sh.width and s.width.pt<=sh.width.pt+35
               and sh.top.pt+sh.height.pt-4<=s.top.pt<500]
        panels.append((sh,labels,colors,below))
    if len(panels)!=2:return result
    (a,la,ca,na),(b,lb,cb,nb)=sorted(panels,key=lambda row:row[0].left)
    if set(la.values())!=set(lb.values()) or a.left.pt+a.width.pt>b.left.pt+1:return result
    diff=[k for k in ca if k in cb and ca[k]!=cb[k]]
    keyed=any(re.search(r'(?:红色|橙色|红柱|橙柱|红字|高亮|深色).{0,10}(?:最低|最高|最小|最大|最优|最集中)',t) for s,t in texts)
    if not keyed and len(diff)>=2 and len(set(ca.values()))>1 and set(ca.values())==set(cb.values()):
        result.append('同页两图中「'+'、'.join(diff[:2])+'」的颜色交换了。颜色若代表对象，请固定。若只突出最优值，要在图边写明色义。')
    if rank and len(la)>=3 and any(re.search('差|高|低|多|少',t) and re.search(r'\d',t) for s,t in texts if 95<s.top.pt<180 and s.width.pt>a.width.pt*1.3):
        if any(not any(label in ''.join(notes) for label in la.values() if len(label)>1) for notes in [na,nb]):
            result.append('两图共同上方有数值对照。若是各自的差额，移到所属图旁，把比较对象写全。共同条件仍留在上方。')
    if len(la)==2 and all(re.search(r'\d',t) for t in la.values()) and re.search('百分点|降低|提高|上升|下降',lead):
        if all(any(t in ''.join(n) for t in la.values()) for n in (na,nb)):
            result.append('总述和两幅图下的读数，是否沿同一个方向做减法？若上面比方法、下面比条件，主比较放同簇，另一方向只补一次。')
    return result




def relation_hints(slide):
    """Only observable cues. Never infer what an unlabelled illustration proves."""
    shapes=list(slide.shapes)
    texts=[(s,s.text.strip()) for s in shapes if s.has_text_frame and s.text.strip()]
    charts=[s for s in shapes if s.has_chart]
    photos=[s for s in shapes if s.shape_type==13 and s.width.pt>110 and s.height.pt>70]
    if not charts and not photos:return []
    main=' '.join(t for s,t in texts if s.top.pt<175)
    active=' '.join(t for s,t in texts if 55<s.top.pt<495)
    out=[]
    if photos:
        for pic in photos:
            lines=[(s,t) for s,t in texts if s.left.pt>=pic.left.pt+pic.width.pt-3 and s.width.pt>65]
            left=[s for s,t in lines if re.search(r'左列|左图|左栏',t)]
            right=[s for s,t in lines if re.search(r'右列|右图|右栏',t)]
            if any(abs(a.top.pt-b.top.pt)>55 and abs(a.left.pt-b.left.pt)<32 for a in left for b in right):
                out.append('同一幅图的左列与右列被上下解释。保留原列次，把短注放回各列下方或贴近两侧。')
                break
        if re.search(r'外推|推广到|适用范围|泛化|推广至',active) and not re.search(r'只对|未测|尚未|仅对|未经|未做|仅限|缺乏|未验证|限于|假设|未覆盖',active):
            out.append('核对外推依据。哪个对象实际经过复核？若主图只比较性能，给出复核的对象与结果或说明未测。')
    declared=re.search(r'(?<![\d.])([二三四五六七八九十]|\d{1,3})\s*(?:种|个|套)(?:\s*[\u4e00-\u9fff]{0,5})?(?:方法|模型|算法|方案)',active)
    if (charts and declared and re.search(r'最[佳强优高低]|第[一二]|领先|夺冠|居首|排名',active)
            and not any(s.has_table for s in shapes)):
        size=declared[1]
        count=int(size) if size.isdigit() else '零一二三四五六七八九十'.index(size)
        categories=set()
        for shape in charts:
            try:
                for axis in shape.chart.plots:
                    categories.update(str(c.label) for c in axis.categories if c.label)
                categories.update(str(s.name) for s in shape.chart.series if s.name)
            except (AttributeError,TypeError,ValueError,IndexError,KeyError):
                categories.clear()
                break
        if 0<len(categories)<count and not re.search(r'其余[^。！？]{0,23}(最高|最低|不超过|不低于|至多|至少)|第三名|剩余.{0,8}(最高|最低)',active):
            out.append(f'正文提到 {count} 个比较对象，图内可定位的类别和系列少于此数。核排名范围，保留全部对手，或就近写出未展示者的最优值及来源。')
    for shape in charts:
        chart=shape.chart
        if not chart.plots:continue
        try:
            categories=[str(c.label) for c in chart.plots[0].categories]
        except (AttributeError,ValueError,TypeError,KeyError,IndexError):
            continue
        if not 2<=len(categories)<=6:continue
        below=[(s,t) for s,t in texts if s.top.pt>=shape.top.pt+shape.height.pt-3 and s.top.pt<490
               and shape.left.pt<=s.left.pt+s.width.pt/2<=shape.left.pt+shape.width.pt]
        def interval(t):
            return bool(re.search(r'\d\s*(?:→|至|到|~|～|–)\s*\d',t))
        if not any(interval(c) for c in categories) and sum(interval(t) for s,t in below)>=len(categories):
            out.append('图上是单档，图下却有同样多的区间。勿让三个时点看似对应三个区间。首尾差放上方，相邻变化另起一行。')
            break
    if charts and re.search(r'均值|平均|总体',main) and re.search(r'每个|每人|逐人|均有|都|全部|总是',active):
        if not re.search(r'\d+\s*(?:人|对|名|个|条|批|组|例|次|项)|例外|未必|不能代表',active):
            out.append('总体变化不能推出每个对象同向。回原数据核配对数、方向与例外。')
    if charts and re.search(r'反向|逆转|双向|相反|互换|两种方向|分组',main) and re.search(r'最优|领先|最好|第一|最高|最低',main):
        out.append('同一对象换方向或换组后，比较基线、可选集合与优劣方向是否相同？原图中的参照不一定参加排名。')
    return out




def _glance(page,slide,plain):
    """Localize visual searches on the actual page. These are prompts, never vetoes."""
    from lxml import etree as ET
    lines=[]
    for b in page.get_text('dict',flags=0)['blocks']:
        for ln in b.get('lines',[]):
            x,y,r,d=ln['bbox']
            if abs(ln.get('dir',[1,0])[1])<.01:
                lines.append(((x+r)/2,(y+d)/2,''.join(s['text'] for s in ln['spans'])))
    photos=[s for s in slide.shapes if s.shape_type==13 and s.width.pt>150 and s.height.pt>100]
    if photos and re.search(r'示意|模块|结构图|原理图|架构图|流程图',plain) and re.search(r'\d',plain) and not re.search(r'图示|示意|图中|示例|实测值|按比例',plain):
        yield '图形是示意还是按实际数量绘制？原图和文字涉及不同实例时，标清实际配置与图示的区别。'
    for shape in slide.shapes:
        if shape.has_table and len(shape.table.rows)*len(shape.table.columns)>48:
            yield '实排有一张大表。逐项查证时将关键列相邻；只有一两组决定结论时，把相关行放大，旁列最强反例。移出记录须能回查。'
        if shape.has_text_frame and shape.text.strip() and len(_flat(shape.text))>=16 and shape.width.pt<470 and 115<shape.top.pt<485:
            x,y,w,h=[v/12700 for v in (shape.left,shape.top,shape.width,shape.height)]
            ys=sorted(yy for xx,yy,s in lines if x<=xx<=x+w and y<=yy<=y+h and _flat(s) and _flat(s) in _flat(shape.text))
            if ys and 1+sum(b-a>7 for a,b in zip(ys,ys[1:]))>=3:
                yield '「'+shape.text.strip()[:13]+'…」在窄栏排到三行或更多。把比较对象和差值留在同一句，先试移至图下通栏。保留必要边界。'
        if shape.has_chart:
            root=ET.fromstring(shape.chart.part.blob)
            plot=root.find('.//{*}barChart')
            if plot is None:continue
            series=plot.findall('./{*}ser')
            if len(series)!=1:continue
            if root.find('.//{*}legend') is not None:
                yield '单系列仍有图例。若图题已说明量，试去掉图例。跨页图框和刻度仍须对齐。'
            ser=series[0]
            labels=[pt.text or '' for pt in ser.findall('./{*}cat//{*}pt/{*}v')]
            vs=[pt.text for pt in ser.findall('./{*}val//{*}pt/{*}v')]
            if len(vs)<5 or len(labels)!=len(vs) or not all(re.fullmatch(r'[-+0-9.eE]+',s or '') for s in vs):continue
            try:vals=list(map(float,vs))
            except ValueError:continue
            if re.search('时点|第.{0,4}[天年月周]|逐[日年月周]|按时间|按原序|剂量|时间序列',plain):continue
            hits=[t for t in labels if len(t)>1 and not t.isdigit() and t in plain]
            if not hits and not re.search('最[高低大小好差优]|排名|参照|基线|例外|最低|均低|均高',plain):continue
            if vals!=sorted(vals) and vals!=sorted(vals,reverse=True):
                yield '需要从 '+str(len(vs))+' 类中定位比较对象。若类别无自然顺序且不跨页对应，试按数值排。若要保留原序，直接标出参照和例外。'
            if hits and not ser.findall('./{*}dPt'):
                yield '正文点名「'+hits[0]+'」，柱图未分色。试用 direct_bars 按名称突出该项，确认同一颜色在前后页含义一致。'


def _thumbnail(page,path):
    z=540/page.rect.width
    pix=page.get_pixmap(matrix=_fitz().Matrix(z,z),alpha=False)
    path.write_bytes(pix.tobytes('png'))


def _inspect(page,slide,area):
    body,cells,plots,images=_features(slide,area)
    text=page.get_text()
    plain=' '.join(body[1:])
    numbers=set(re.findall(r'(?<![.\d])[-−+]?\d+(?:\.\d+)?(?:%|°)?',text))
    weight=_weight(slide,body,cells,plots,images)
    gaps=list(label_gaps(page,slide))
    mapping=pair_hints(slide)+relation_hints(slide)
    hints=[r['message'] for r in gaps]+mapping+list(_glance(page,slide,plain))[:2]+list(_short_lines(page,slide))[:2]+weight.pop('notes')
    for table in cells:
        if not table or len(table)<3:continue
        numeric=sum(sum(bool(re.fullmatch(r'[−+\-]?\d+(?:\.\d+)?%?',v.strip())) for v in col)>=2
                    for col in list(zip(*table[1:]))[1:])
        if not plots and numeric and re.search('增加|提高|上升|下降|更[快多少低高好差]|领先|比.{1,16}[高低]|相差|降低|升高|缩短|改善|反而|差异',plain):
            hints.append('结论在比方向，主体是数表。试画同轴比较。若比较一项与多个参照，可用 difference_plot，逐格核算则保留表。')
            break
    if plots and cells and any(re.fullmatch(r'\s*\d+\s*/\s*\d+\s*',v) for table in cells for row in table for v in row):
        hints.append('图表同列频数和比例。若每组分母相同，试把分母随类别标注，仅在反例旁写次数。需要逐格核算时保留表。')
    for shape in slide.shapes:
        if not shape.has_table:continue
        from pptx.enum.dml import MSO_COLOR_TYPE
        marks=set()
        for i,row in enumerate(shape.table.rows):
            for j,cell in enumerate(row.cells):
                if not i or not j:continue
                for par in cell.text_frame.paragraphs:
                    for run in par.runs:
                        col=run.font.color
                        if col.type==MSO_COLOR_TYPE.RGB:
                            r,g,b=col.rgb
                            if r>max(g,b)+55:marks.add((i,j))
        if len(marks)==2 and all(len(set(z))==2 for z in zip(*marks)):
            hints.append('两个红色强调格分属不同行、不同列。复核是否正好对应主句，若在比较同一条件或指标，优先同行或同列强调。')
            break
    candidates=[s for s in body if len(_flat(s))>=11]
    pairs=[(a,b) for i,a in enumerate(candidates) for b in candidates[i+1:]
           if SequenceMatcher(None,_flat(a),_flat(b)).ratio()>.78]
    if pairs:
        a,b=pairs[0]
        hints.append(f'两处文字相近「{a[:23]}」和「{b[:23]}」。若第二处没有新增条件或判断，可移入备注。')
    if (plots or images) and max(plots+images)<.14 and sum(plots+images)<.27 and len(_flat(plain))>130:
        hints.append('主图偏小且说明较多，先放大确认关键字、图例、比例尺，优先归还图幅。')
    if len(plots)>=2 and any(n<.085 for n in plots):
        hints.append('小图较多，核对完整图例、负数及相近读数，能共用一轴时试排合图。')
    if re.search('因果|导致|促使|证明|决定了|归因',plain) and not re.search('不能|无法|不足以|尚未|不代表|不等于',plain):
        hints.append('检查因果动词能否由当前对照支持，尤其注意同时改变的因素。')
    if plots and any(re.fullmatch(r'[-+−]?\d+\.\d{6,}%?',word[4]) for word in page.get_text('words')):
        hints.append('图面出现六位以上小数，查自动刻度和标签格式，按有意义的精度显示。')
    return dict(title=body[0] if body else '',numbers=sorted(numbers),charts=plots,images=images,
                tables=len(cells),label_gaps=gaps,relations=mapping,details=weight,characters=len(_flat(plain)),hints=hints)

def _proof(old,new,ix,jx,path):
    from PIL import Image
    board=Image.new('RGB',(1936,540),(217,226,236))
    for pos,doc,i in [(0,old,ix),(976,new,jx)]:
        page=doc[i]
        z=min(960/page.rect.width,540/page.rect.height)
        pm=page.get_pixmap(matrix=_fitz().Matrix(z,z),alpha=False)
        board.paste(Image.frombytes('RGB',(pm.width,pm.height),pm.samples),
                    (pos+(960-pm.width)//2,(540-pm.height)//2))
    board.save(path)

def _fitz():
    try:import pymupdf as pdf
    except ImportError:import fitz as pdf
    return pdf

def _prior(job,root):
    for step in reversed(sorted(job.events.glob('*.json'))):
        event=json.loads(step.read_text('utf8'))
        if event['action']!='review' or not event['ok']:continue
        meta=event['data'].get('readback')
        if not meta:continue
        data=Path(meta['path'])
        if data.parent==root or not data.is_file() or sha256(data.read_bytes()).hexdigest()!=meta['sha256']:continue
        prior=json.loads(data.read_text('utf8'))
        old=Path(event['data']['pdf']['path'])
        if old.is_file() and sha256(old.read_bytes()).hexdigest()==event['data']['pdf']['sha256']:
            return prior,old
    return None,None

def inspect(job,root,report,pptx,pdf):
    """Hints supplement the existing review; they are not scores or automatic verdicts."""
    lib=_fitz()
    result={}
    pres=Presentation(pptx)
    visible=report['visible_pages']
    palette=color_checks(pres,visible)
    old,oldfile=_prior(job,root)
    with lib.open(str(pdf)) as cur:
        if len(cur)!=len(visible):raise ValueError('可见页与 PDF 不一致')
        earlier=lib.open(str(oldfile)) if oldfile else None
        try:
            for ix,n in enumerate(visible):
                if n not in report['body_pages']:continue
                row=_inspect(cur[ix],pres.slides[n-1],pres.slide_width*pres.slide_height)
                row['index']=ix
                row['thumbnail']=f'首读-{n:02}.png'
                _thumbnail(cur[ix],root/row['thumbnail'])
                if str(n) in palette:row['hints'][:0]=palette[str(n)]
                result[str(n)]=row
                if earlier is None or str(n) not in old:continue
                before=old[str(n)]
                old_ix=before['index']
                if old_ix>=len(earlier):continue
                if before['title']!=row['title']:
                    row['hints'].append('标题或页序已变，按本次题目重新匹配原始证据。')
                    continue
                lost=set(before['numbers'])-set(row['numbers'])
                if lost:
                    row['removed_values']=sorted(lost)
                    row['hints'].append('排版后不再提取到 '+ '、'.join(sorted(lost)[:6])+'。检查分母、例外与关键读数是否仍可定位。')
                if (len(row['charts'])<len(before['charts']) or len(row['images'])<len(before['images'])):
                    row['hints'].append('图像或原生图表减少，核对合并后能否看见原有对照。')
                if row['characters']>before['characters']*1.4+25:
                    row['hints'].append('说明字数明显增加，先看新增文字是否改变判断。')
                row['pair']=f'对读-{n:02}.png'
                _proof(earlier,cur,old_ix,ix,root/row['pair'])
        finally:
            if earlier is not None:earlier.close()
    path=root/'读图复核.json'
    path.write_text(json.dumps(result,ensure_ascii=False,indent=2),'utf8')
    hints=[f'第{n}页 '+s for n,t in result.items() for s in t['hints']]
    hints.sort(key=lambda s:not ('颜色交换' in s or '同一个方向做减法' in s or '上一页灰色' in s or '负轴刻度' in s or '原生条形' in s))
    if any(t.get('pair') for t in result.values()):print('对读图片左为上次实排，右为本轮，按同页同题比对。')
    if result:print('先看 首读-页码.png，指出结论来自哪两个对象，再放大核读。')
    if hints:print('请用实页核对，下列仅为线索。',*hints[:5],sep='\n')
    return path

