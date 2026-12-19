"""Shared decisions at authoring and on strict OOXML readback."""
import re, math
from delivery_preflight import NS, object_text

STAGES=set("""研究背景 研究意义 研究现状 国内外研究现状 研究动机 研究目的 研究目标 研究问题 科学问题
关键科学问题 研究思路 研究内容 研究假设 研究方案 研究设计 研究方法 研究对象 理论基础 理论分析
实验设计 实验方法 实验方案 实验装置 数据与方法 材料与方法 方法与数据 技术路线 模型构建 模型验证
实验验证 方法验证 研究结果 实验结果 仿真结果 结果分析 结果与分析 研究讨论 结果与讨论 分析与讨论
研究结论 实验结论 结论与讨论 结论与展望 研究局限 研究局限性 发展前景 局限与展望 总结与展望 总结 结论 讨论 展望
文献导读 文献综述 相关工作 文献评述 研究进展 工作进展 阶段成果 创新点 研究创新 研究计划 工作计划
后续工作 未来工作 后续计划 预期成果 问题与对策 研究基础 可行性分析 主要贡献 研究展望 教学目标
基本原理 方法原理 案例分析 应用验证 应用场景 课堂讨论 本章小结""".split())

# Only the nominal uses below go to human review. Explicit question markers
# and punctuation elsewhere in the subtitle still pass through header_error.
NOMINAL=re.compile(r'^(?:有无|几种)(?=[^？?：:\s]{1,32}(?:对比|比较|分析|评估|表征|分类|分布|曲线|试验|实验|研究)$)|(?<=[A-Za-z0-9])-(?=[\u4e00-\u9fff])|(?<=[\u4e00-\u9fff])-(?=[A-Za-z0-9])')
def header_terms(value):
    return [m.group() for m in NOMINAL.finditer(value.partition('：')[2])]

def header_error(value):
    if not isinstance(value,str) or value.split('：')[0] not in STAGES:
        return '正文页眉用研究阶段，如研究方法或研究结果：拍摄角度的影响。其他阶段见 hierarchy.STAGES'
    if value in STAGES:
        return ''
    tail=value.partition('：')[2]
    from final_review import SPEECH
    # Reject doubled dashes and a separated dash, including mixed scripts.
    if re.search(r'--|(?:^|\s)-|-(?:$|\s)',tail):
        return '页眉不用破折号或分隔线：'+tail
    tail=NOMINAL.sub('X',tail)
    if (not tail.strip() or tail!=tail.strip() or SPEECH.search(tail) or re.search(r'为啥|咋样|靠谱吗|靠谱嘛|靠谱不|行不行|好不好|行吗|有多(?:大|强|高|好|快|低|少|远|长|重要)|会不会|是不是|靠啥|要不要|[吧嘛呀啊呗啦]$|[┃│︲⸺⸻]|为什[麼么]',tail) or re.search(
            r'[|｜丨︱‖—―–﹘﹣－:：?？!！。；;\r\n]|(?<![a-zA-Z0-9])-|-(?![a-zA-Z0-9])|何以|哪一|究竟|到底|咋|为啥|何种|何处|如何|怎样|怎么|为何|为什么|能否|可否|是否|何时|哪些|哪个|什么|多少|哪里|哪种|几种|有无|可不可以|能不能|可不可|有没有|是不是|[吗呢么]$',tail)):
        return '副题限中文冒号后的一项学术短语。疑问句移入讨论，具体判断放入总述。请核对 '+value.partition('：')[2]
    return ''

def bad_format(fmt):
    # Ignore quoted literals, escaped glyphs and conditions. Digits 1–9 are literals.
    raw=re.sub(r'"[^"]*"|\\.|\[[^]]*\]','',fmt)
    return bool(re.search(r'[0#?]\.[0#?]*[1-9]',raw))

def structure_error(value):
    if isinstance(value,str) and (value in ('parallel','shared','focus','notes','locate','rows','flow') or
            (value.startswith('open:') and len(value[5:].strip())>=6)):
        return ''
    return '每页指定 structure。独立组 parallel，同一问题双判据 shared，单一证据 focus，整图解读 notes，局部回指 locate，分行 rows，流程 flow，开放页 open:具体共享依据与归属'

def flat_sidebars(nodes,roles,boxes):
    """Use local geometry, independent of declared layout, left/right order or bullets.
    boxes hold edges in points. Only stacked, compound explanations need local cues.
    """
    from final_review import specific_label
    def prefix(i):
        runs=nodes[i].findall('p:txBody/a:p/a:r',NS)
        parts=[]
        for r in runs:
            prop=r.find('a:rPr',NS)
            if prop is None or prop.get('b') not in ('1','true'):
                break
            parts.append(r.findtext('a:t','',NS))
        token=''.join(parts).strip()
        if token and len(token)<len(object_text(nodes[i]).strip()) and specific_label(token):
            return re.sub(r'[^\w]','',token).casefold()
    def above(i,allowed):
        x,y,r,b=boxes[i]
        return {k for k,(l,t,u,v) in boxes.items() if roles[k] in allowed
                and min(u,r)-max(l,x)>.5*min(r-x,u-l) and -1<=y-v<=36}
    def cues(i):
        x,y,r,b=boxes[i]
        keys=above(i,{'group','subheading','dark_label','main_column_heading',
                      'pale_label','pale_long_label','gradient_label'})
        for k,(l,t,u,v) in boxes.items():
            if roles[k] in ('dark_label','pale_label','pale_long_label','group') and -1<=x-u<=42 and t-4<=y<=v:
                keys.add(k)
        terms={re.sub(r'[^\w]','',object_text(nodes[k])).casefold() for k in keys
               if specific_label(object_text(nodes[k]))}
        word=prefix(i)
        if word:
            terms.add(word)
        return terms
    for fig,(l,t,u,v) in boxes.items():
        if roles[fig] not in ('picture','chart') or (u-l)*(v-t)<32000:
            continue
        for side in ('left','right'):
            items=[i for i,(x,y,r,b) in boxes.items() if roles[i] in ('body','short_body','left_single','left_multiline')
                   and min(v,b)-max(t,y)>0 and (r<=l+1 if side=='left' else x>=u-1)]
            items.sort(key=lambda i:boxes[i][1])
            for pos,i in enumerate(items):
                x,y,r,b=boxes[i]
                for j in items[pos+1:]:
                    a,c,d,e=boxes[j]
                    if c<b-1 or min(r,d)-max(x,a)<.6*min(r-x,d-a):
                        continue
                    # The native one-line box is about 40 pt. Never infer complexity
                    # from character count, or penalize two simple peer statements.
                    if min(b-y,e-c)<55:
                        continue
                    if any(roles[k]=='divider' and b-1<=(m+q)/2<=c+1 and
                           g<=min((a+d)/2,(x+r)/2)<=max((a+d)/2,(x+r)/2)<=h
                           for k,(g,m,h,q) in boxes.items()):
                        continue
                    if any(roles[k]=='frame' and g<=x+1 and m<=y+1 and h>=r-1 and b-1<=q<=c+1
                           for k,(g,m,h,q) in boxes.items()):
                        continue
                    first,second=cues(i),cues(j)
                    if first-second and second-first:
                        continue
                    yield fig,side,[i,j]
                    break
                else:
                    continue
                break


def shared_columns_error(rows):
    """One common question, two local judgements. Boxes are (left,top,width,height)."""
    from final_review import specific_label
    content=[o for o in rows if o['role'] not in
             ('header','header_rule','heading','independent_condition','source','summary_label')]
    def by(role):
        return sorted((o for o in content if o['role']==role),key=lambda o:o['box'][0])
    if len(content)!=8 or any(not o.get('box') for o in content):
        return '保留一框一总题，左右各一图、一条判据和一段解释'
    frame,head,images,titles,notes=map(by,('frame','dark_label','picture','pale_long_label','body'))
    if list(map(len,(frame,head,images,titles,notes)))!=[1,1,2,2,2]:
        return '每栏从图片读到浅色直角分题和对应正文'
    names=[re.sub(r'\s+','',o['text']) for o in head+titles]
    if len(set(names))!=3 or not all(specific_label(v) for v in names) or any(
            not o['text'].strip() for o in notes):
        return '写清共同任务、不同判据和对应解释'
    def edges(o):
        x,y,w,h=o['box']
        return x,y,x+w,y+h
    x,y,r,b=edges(frame[0])
    l,t,u,base=edges(head[0])
    if max(abs(x-l),abs(y-t),abs(r-u))>0.5:
        return '总题须覆盖共同框的上沿'
    a,c=map(edges,titles)
    if max(abs(a[i]-c[i]) for i in (1,3))>0.5:
        return '同级判据条须齐顶同高'
    prior=x
    for col in zip(images,titles,notes):
        boxes=list(map(edges,col))
        axes=[(l+r)/2 for l,t,r,b in boxes]
        left=min(z[0] for z in boxes)
        right=max(z[2] for z in boxes)
        if left<=prior or right>=r or max(axes)-min(axes)>1:
            return '图、分题、正文同轴，栏缝留空，不能互换或跨框'
        if (boxes[0][1]<base+5.34 or boxes[1][1]<=boxes[0][3]
                or boxes[2][1]<boxes[1][3]+5.34 or boxes[2][3]>b+.25):
            return '按总题、原图、分题、正文顺排，题下留净距，末行归框'
        prior=right
    return ''


def picture_outline(node,box,images):
    """Only an unfilled, visible, axis-aligned rectangular locator inside one picture."""
    if (not box or min(box[2:])<=0 or (object_text(node) or '').strip()
            or node.find('p:spPr/a:noFill',NS) is None
            or node.find('p:spPr/a:ln/a:solidFill',NS) is None
            or node.find("p:spPr/a:prstGeom[@prst='rect']",NS) is None):
        return False
    xf=node.find('p:spPr/a:xfrm',NS)
    if xf is None or xf.get('rot','0')!='0':return False
    x,y,w,h=box
    return sum(a-.01<=x and b-.01<=y and x+w<=a+c+.01 and y+h<=b+d+.01
               for a,b,c,d in images if c*d>w*h)==1


def spanning_evidence(boxes,panels,media,roles):
    """Find a single shared tier before/after aligned, independently evidenced groups.
    A spanning frame has to align to the outside edges; an image stays centered.
    No exemption for straggling panels, intrusions, staggered edges or unbound media.
    """
    if not 2<=len(panels)<=4:return None
    claimed=set().union(*panels.values())
    remainder=media-claimed
    if len(remainder)>1:return None
    candidates=remainder or panels
    for full in candidates:
        # An unframed panel is only allowed for a common picture, chart or table.
        if full not in panels and roles.get(full) not in ('picture','chart','table'):continue
        if full in panels and not (panels[full]&media):continue
        peers=[f for f in panels if f!=full]
        if not 2<=len(peers)<=3 or any(not panels[f]&media for f in peers):continue
        for axis in (0,1):
            ortho=1-axis
            peers.sort(key=lambda k:boxes[k][axis])
            # Every local frame lies on the same tier. Keep a gutter between siblings.
            if any(boxes[i][axis+2]+4>boxes[j][axis] for i,j in zip(peers,peers[1:])):continue
            if any(max(boxes[i][q] for i in peers)-min(boxes[i][q] for i in peers)>1
                   for q in (ortho,ortho+2)):continue
            a,b=boxes[peers[0]][axis],boxes[peers[-1]][axis+2]
            u,v=boxes[full][axis],boxes[full][axis+2]
            if full in panels:
                if max(abs(a-u),abs(b-v))>1:continue
            elif (abs((u+v)-(a+b))>4 or u<a-1 or v>b+1 or
                  any(not u<=(boxes[k][axis]+boxes[k][axis+2])/2<=v for k in peers)):continue
            if not (boxes[full][ortho+2]+4<=min(boxes[k][ortho] for k in peers)
                    or boxes[full][ortho]>=max(boxes[k][ortho+2] for k in peers)+4):
                continue
            return full
    return None


def inspect_page(nodes,roles,number,structure,box_pt,targets=None):
    """Use registered identities, actual bounds and actual header text, even for old work files."""
    def issue(kind,**detail):
        return dict(slide=number,kind='strict_'+kind,**detail)
    for k,r in roles.items():
        if r=='header':
            h=nodes[k]
            title=object_text(h)
            error=header_error(title)
            if error or len(h.findall('p:txBody/a:p',NS))!=1 or h.find('.//a:br',NS) is not None:
                yield issue('academic_header',shape_id=k,text=title,fix=error or '页眉限单行')
    yield from check_flow_styles(nodes,roles,number)
    if structure_error(structure):
        yield issue('structure_required',fix=structure_error(structure))
        structure=''
    boxes={}
    for k,r in roles.items():
        b=box_pt(nodes[k])
        if b:
            x,y,w,h=b
            boxes[k]=(x,y,x+w,y+h)
    def ids(*names):
        return {k for k in boxes if roles[k] in names}
    # Native body only, called outside the revision/legacy path. Compare the
    # start of text after the bullet, including actual inset and paragraph margin.
    def origin(k):
        body=nodes[k].find('p:txBody/a:bodyPr',NS)
        para=nodes[k].find('p:txBody/a:p/a:pPr',NS)
        if body is None or para is None or para.get('algn','l')!='l' or para.get('marL') is None:
            return None
        return boxes[k][0]+(int(body.get('lIns','91440'))+int(para.get('marL')))/12700
    for head in ids('heading'):
        for condition in ids('independent_condition'):
            a,b=origin(head),origin(condition)
            if a is None or b is None or abs(a-b)>.25:
                yield issue('condition_text_origin',heading_id=head,shape_id=condition,
                            heading_pt=a,condition_pt=b,fix='按框左沿、左内距和段落左缩进对齐首字')
    def inside(i,j):
        x,y,a,b=boxes[i]
        l,t,r,d=boxes[j]
        return x>=l-.25 and y>=t-.25 and a<=r+.25 and b<=d+.25
    def apart(i,j):
        x,y,a,b=boxes[i]
        l,t,r,d=boxes[j]
        return a<=l+1 or r<=x+1 or b<=t+1 or d<=y+1
    def badge_shape(k):
        geom=nodes[k].find('p:spPr/a:prstGeom',NS)
        return geom.get('prst') if geom is not None else None
    # Flipped or rotated titles have no axis-aligned box, but still have a preset.
    for i,role in roles.items():
        if role in ('dark_label','pale_label','pale_long_label','gradient_label','group','main_column_heading','subheading') and badge_shape(i) in ('trapezoid','nonIsoscelesTrapezoid'):
            yield issue('trapezoid_title',shape=i,fix='新制题签用矩形，勿用梯形压框')
    def center(i,axis):
        b=boxes[i]
        return (b[axis]+b[axis+2])/2
    media=ids('picture','chart','table','group_container')
    prose=ids('body','left_single','left_multiline','short_body','local_result','structural_output','result')
    frames=ids('frame')
    labels=ids('dark_label')
    numbers={i for i in labels if re.fullmatch(r'\s*(?:\d+|[A-Za-z]|[一二三四五六七八九十])\s*',object_text(nodes[i]))}
    labels-=numbers
    groups=ids('group','main_column_heading','subheading')|labels|ids('gradient_label')
    pale=ids('pale_label','pale_long_label')
    arrows=ids('flow_arrow')|{k for k,r in roles.items() if r=='connector' and k in nodes}
    dividers=ids('divider')
    # Two independent exhibits: data plus local explanations on both sides of a cut.
    def split(pool,axis):
        for i in pool:
            edge=boxes[i][axis+2]
            left={j for j in pool if boxes[j][axis+2]<=edge}
            right={j for j in pool-left if boxes[j][axis]>=edge-1}
            if right and left|right==pool:
                yield left,right
    def pairs():
        for axis in (0,1):
            for left,right in split(media,axis):
                a=max(boxes[i][axis+2] for i in left)
                b=min(boxes[i][axis] for i in right)
                if (any(boxes[i][axis+2]<=b+1 for i in prose) and
                    any(boxes[i][axis]>=a-1 for i in prose)):
                    return True
        return False
    independent=len(media)>=2 and pairs()
    # Pure text may remain open for background/discussion, not two detached result columns.
    text_columns=not media and any(
        any(boxes[i][2]<=min(boxes[j][0] for j in right)+1 for i in prose)
        and any(boxes[i][0]>=max(boxes[j][2] for j in left)-1 for i in prose)
        for left,right in split(groups,0))
    if text_columns and structure.startswith('open:'):
        yield issue('open_columns_review',fix='并列文字栏用 rows 建立同级标记，各有独立证据则用 parallel。开放背景或讨论按行排')
    # A title spans the top edge, or straddles its midpoint. Each frame needs its own content.
    panels={}
    for f in frames:
        x,y,r,b=boxes[f]
        for t in labels:
            u,v,w,z=boxes[t]
            if (abs(center(t,0)-center(f,0))<=.5 and
                ((abs(v-y)<=.5 and abs(u-x)<=.5 and abs(w-r)<=.5) or
                 (abs(center(t,1)-y)<=.5 and u>x and w<r))):
                members={i for i in media|prose|pale|ids('flow_node') if inside(i,f) and boxes[i][1]>=z-1}
                if members:
                    panels[f]=members
    span=spanning_evidence(boxes,panels,media,roles) if structure in ('rows','parallel') else None
    if span is not None:
        for i in media:
            for j in media:
                if j>i and not apart(i,j):
                    yield issue('overlapping_panel_media',shapes=[i,j],fix='通栏图与下级证据必须各自可见。局部放大请另留空间，不能覆盖原读图区。')
    valid=(len(panels)>=2 and all(apart(i,j) for i in panels for j in panels if i!=j)
           and all(i==span or any(i in m for m in panels.values()) for i in media))
    if structure=='parallel' and valid:
        outside=[i for i in prose if not any(i in m for m in panels.values())]
        if outside:
            yield issue('panel_text_outside',shapes=sorted(outside),fix='组内文字归框，共同条件和收束用对应角色')

    # A continuous separator and aligned title bands are an alternative to individual frames.
    def band_layout():
        for axis in (0,1):
            cross=1-axis
            for line in dividers:
                bar=boxes[line]
                if bar[axis+2]-bar[axis]>1:
                    continue
                boundary=center(line,axis)
                columns=[]
                for side in (-1,1):
                    members={k for k in media|prose|labels if (center(k,axis)-boundary)*side>0}
                    if not (members&prose and len(members&labels)==1 and (not media or members&media)):
                        break
                    title=next(iter(members&labels))
                    x,y,r,b=boxes[title]
                    if any(boxes[k][1]<b-1 or boxes[k][0]<x-1 or boxes[k][2]>r+1 for k in members-{title}):
                        break
                    if any(boxes[k][axis]-boundary<1 if side>0 else boundary-boxes[k][axis+2]<1 for k in members):
                        break
                    if any(bar[cross]>center(k,cross) or bar[cross+2]<center(k,cross) for k in members):
                        break
                    columns.append((title,members))
                if len(columns)==2 and (columns[0][1]|columns[1][1])==media|prose|labels:
                    a,b=(boxes[k] for k,_ in columns)
                    if abs(a[cross]-b[cross])<=1 and abs(a[cross+2]-b[cross+2])<=1:
                        return True
        return False
    def local_rows():
        # Only admit a complete set of horizontal bands with a figure and its own text.
        if (structure!='rows' or not 2<=len(media)<=3 or media!=ids('picture')
                or len(groups)!=len(media) or groups!=ids('group') or len(prose)!=len(media)
                or len(dividers)!=len(media)-1):
            return False
        lines=sorted((boxes[i] for i in dividers),key=lambda b:b[1])
        if any(b[3]-b[1]>1 for b in lines): return False
        prev_axis=None
        for j,(pic,head,note) in enumerate(zip(*(sorted((boxes[k] for k in pool),key=lambda b:b[1])
                                                for pool in (media,groups,prose)))):
            row=(pic,head,note)
            if (pic[2]>head[0] or abs(head[0]-note[0])>1 or note[1]<head[3]-1
                    or not head[1]-10<=(pic[1]+pic[3])/2<=note[3]+10):
                return False
            axis=((pic[0]+pic[2])/2,head[0])
            if prev_axis and any(abs(a-b)>1 for a,b in zip(prev_axis,axis)): return False
            prev_axis=axis
            for i in (j-1,j):
                if 0<=i<len(lines):
                    x,y,r,b=lines[i]
                    if any(v[0]<x-1 or v[2]>r+1 or (v[1]<b if i<j else v[3]>y) for v in row):
                        return False
        return True
    def measurement_rows():
        # C6. A method and condition flank a trace opposite a named reading.
        pools=(labels,ids('pale_long_label'),media,ids('body'),ids('result'))
        count=len(media)
        if (structure!='rows' or count not in (2,3) or media!=ids('picture')
                or groups!=labels or pale!=pools[1] or prose!=pools[3]|pools[4]
                or len(dividers)!=count-1 or any(len(pool)!=count for pool in pools)):
            return False
        lines=sorted(boxes[k] for k in dividers)
        lines.sort(key=lambda b:b[1])
        axes=None
        for j,row in enumerate(zip(*(sorted(pool,key=lambda k:center(k,1)) for pool in pools))):
            title,cond,pic,name,val=map(boxes.get,row)
            if (abs(title[0]-cond[0])>1 or abs(title[2]-cond[2])>1 or title[3]>cond[1]+.1
                    or title[2]>pic[0] or pic[2]>min(name[0],val[0]) or name[3]>val[1]
                    or abs(center(row[3],0)-center(row[4],0))>1
                    or not max(title[1],name[1])<=center(row[2],1)<=min(cond[3],val[3])):
                return False
            current=[center(k,0) for k in row]
            if axes and any(abs(a-b)>1 for a,b in zip(axes,current)):return False
            axes=current
            for i in (j-1,j):
                if 0<=i<len(lines):
                    x,y,r,b=lines[i]
                    if b-y>1 or any(boxes[k][0]<x-1 or boxes[k][2]>r+1 or
                                    (boxes[k][1]<=b if i<j else boxes[k][3]>=y) for k in row):
                        return False
        return True
    def two_metric_rows():
        # Same traces and two repeated metric columns. A divider must span every row.
        count=len(media)
        if (structure!='rows' or count not in (2,3) or media!=ids('picture') or groups!=labels
                or len(labels)!=count or len(ids('pale_long_label'))!=count or len(dividers)!=count-1
                or len(ids('pale_label'))!=count*2 or len(ids('result'))!=count*2 or prose!=ids('result')):
            return False
        lines=sorted((boxes[k] for k in dividers),key=lambda b:b[1])
        if any(b-y>1 for x,y,r,b in lines):return False
        prior=None
        for j in range(count):
            low=lines[j-1][3] if j else -1
            high=lines[j][1] if j<count-1 else float('inf')
            def part(pool):
                return sorted([i for i in pool if low<boxes[i][1] and boxes[i][3]<high],key=lambda i:center(i,0))
            tags,conditions,pictures,heads,vals=map(part,[labels,ids('pale_long_label'),media,ids('pale_label'),ids('result')])
            if list(map(len,(tags,conditions,pictures,heads,vals)))!=[1,1,1,2,2]:return False
            tag,cond,pic=tags[0],conditions[0],pictures[0]
            row=tags+conditions+pictures+heads+vals
            if (any(boxes[k][0]<line[0]-1 or boxes[k][2]>line[2]+1 for line in lines for k in row)
                or any(abs(boxes[tag][i]-boxes[cond][i])>1 for i in (0,2))
                or boxes[tag][3]>boxes[cond][1]+.1 or boxes[cond][2]>boxes[pic][0]
                or not boxes[tag][1]<=center(pic,1)<=boxes[cond][3]
                or any(boxes[k][0]<boxes[pic][2] for k in heads+vals)
                or any(boxes[a][2]>boxes[b][0] for a,b in (heads,vals))
                or any(abs(center(a,0)-center(b,0))>1 or boxes[a][3]>boxes[b][1]
                       or not boxes[a][1]<=center(pic,1)<=boxes[b][3] for a,b in zip(heads,vals))):return False
            names=[object_text(nodes[k]).strip() for k in heads]
            axes=[center(k,0) for k in row]
            if len(set(names))<2 or (prior and (prior[0]!=names or any(abs(a-b)>1 for a,b in zip(axes,prior[1])))):return False
            prior=(names,axes)
        return True
    banded=not panels and bool(dividers) and (band_layout() or local_rows() or measurement_rows() or two_metric_rows())
    if structure=='shared':
        images=[box_pt(nodes[k]) for k in ids('picture') if box_pt(nodes[k])]
        problem=shared_columns_error([dict(role=role,box=box_pt(nodes[k]),text=object_text(nodes[k]) or '')
                                      for k,role in roles.items()
                                      if not (role=='shape' and picture_outline(nodes[k],box_pt(nodes[k]),images))])
        if problem:
            yield issue('shared_columns',fix=problem)
    elif independent or structure=='parallel' or valid:
        if not banded and (not valid or (independent and sum(bool(m&media and m&prose) for m in panels.values())<2)):
            yield issue('independent_panels',media=sorted(media),frames=sorted(panels),
                        fix='同级组题与内容成套。可用 p.panel 或 paired_columns 的实底题签和贯穿组间的分隔线')
        if valid:
            for i in panels:
                for j in panels:
                    if j<=i or span in (i,j):
                        continue
                    a,b=boxes[i],boxes[j]
                    for axis in (0,1):
                        if min(a[axis+2],b[axis+2])-max(a[axis],b[axis])>.7*min(a[axis+2]-a[axis],b[axis+2]-b[axis]):
                            if max(abs(a[k]-b[k]) for k in (axis,axis+2))>1:
                                yield issue('panel_alignment',shapes=[i,j],fix='同排框齐顶齐底，同列框齐两侧。内容不同可分配不同栏宽')
    if structure=='flow':
        steps=pale|labels|ids('flow_node')|groups
        if not arrows or len(steps)<2:
            yield issue('flow_links',fix='真实传递须有节点和原生连接。整张原图用 focus')
        # Linear native sequences. Exclude secondary labels elsewhere on the page.
        for role in ('pale_label','pale_long_label','flow_node','dark_label'):
            if role=='pale_label' and not ids('flow_arrow'):continue
            row=ids(role)-numbers
            if len(row)<2 or (role=='dark_label' and len(row)==2 and ids('pale_long_label','flow_node')):
                continue
            if max(boxes[i][1] for i in row)-min(boxes[i][1] for i in row)>3:
                continue
            seq=sorted(row,key=lambda k:center(k,0))
            for a,b in zip(seq,seq[1:]):
                if any({int(v.get('id')) for v in nodes[k].findall('p:nvCxnSpPr/p:cNvCxnSpPr/*',NS)
                        if v.tag.rsplit('}',1)[-1] in ('stCxn','endCxn') and v.get('id','').isdigit()}=={a,b}
                        for k in arrows if roles[k]=='connector'):
                    continue
                edges=set()
                for k in arrows:
                    if roles[k]!="connector":continue
                    pair=[nodes[k].find(".//a:"+tag,NS) for tag in ("stCxn","endCxn")]
                    if all(t is not None and t.get("id","").isdigit() for t in pair):
                        edges.add(tuple(int(t.get("id")) for t in pair))
                if len(row)==2 and len(steps)==4 and len(edges)==4 and all(
                        (a,m) in edges and (m,b) in edges for m in steps-{a,b}):
                    continue
                if boxes[a][2]>=boxes[b][0]:
                    continue
                # A full panel is the node when its title spans its top edge.
                def centers(k):
                    ys=[center(k,1)]
                    for f in panels:
                        if role=='dark_label' and abs(center(k,0)-center(f,0))<=.5 and abs(boxes[f][1]-boxes[k][1])<=.5:
                            ys.append(center(f,1))
                    return ys
                if not any(boxes[a][2]-1<=center(i,0)<=boxes[b][0]+1 and
                           all(any(abs(center(i,1)-y)<=55 for y in centers(k)) for k in (a,b)) and nodes[i].find(".//a:prstGeom[@prst='rightArrow']",NS) is not None
                           for i in ids('flow_arrow')):
                    yield issue('flow_gap',shapes=[a,b],fix='逐段标明实际传递，不能用一支无关箭头代替整条路径')
    if structure=='focus' and not (len(media)==1 or len(panels)==1 or ids('flow_node')):
        yield issue('focus_evidence',fix='focus 只含一个图、表或主框。同组图表与原值表用 open: 并写明行列与图中对象怎样对应。独立解释分组用 parallel。多图共享尺度或开放文字页用 open:具体依据。')
    if structure.startswith('open:') and independent:
        yield issue('open_conflicts_with_evidence')
    loose={i for i in groups if not any(inside(i,f) for f in panels)}
    # Numbered notes share an axis. Numbers that belong inside the graphic are not row numbers.
    attached={}
    for i in loose-labels:
        near=[j for j in numbers if -1<=boxes[i][0]-boxes[j][2]<=42 and abs(center(i,1)-center(j,1))<=10]
        if len(near)==1:
            attached[i]=near[0]
    if structure in ('rows','notes','locate','focus') and len(attached)>=2:
        for i,a in attached.items():
            for j,b in attached.items():
                if j<=i or abs(center(a,0)-center(b,0))>70:
                    continue
                if badge_shape(a)!=badge_shape(b):
                    yield issue('number_shape',shapes=[a,b],fix='同列同组编号统一使用圆形或方形')
                if (a==b or abs(center(a,0)-center(b,0))>1 or abs(boxes[i][0]-boxes[j][0])>1 or
                    abs((boxes[i][1]-boxes[a][1])-(boxes[j][1]-boxes[b][1]))>2 or
                    object_text(nodes[a])==object_text(nodes[b])):
                    yield issue('number_alignment',shapes=[a,b],fix='编号列同轴，首行标题左缘对齐，逐项核对编号')
    if structure=='locate' or targets:
        linked=set()
        if not isinstance(targets,list):
            targets=[]
        for rec in targets:
            try:
                t,n,pic,line=(rec[k] for k in ('title','badge','picture','line'))
                if (attached.get(t)!=n or pic not in ids('picture') or t in linked or roles.get(line)!='leader'
                        or not rec['detail'].strip() or not all(0<=rec[a]<=1 for a in ('u','v'))):
                    raise ValueError
                tr=nodes[line].find('p:spPr/a:xfrm',NS)
                off,ext=tr.find('a:off',NS),tr.find('a:ext',NS)
                if tr.get('rot','0')!='0' or nodes[line].find("p:spPr/a:ln/a:tailEnd[@type='triangle']",NS) is None:
                    raise ValueError
                ends=[]
                for k,key in enumerate('xy'):
                    lo=int(off.get(key))/12700
                    hi=lo+int(ext.get('c'+key))/12700
                    start,tip=(hi,lo) if tr.get(('flipH','flipV')[k]) in ('1','true') else (lo,hi)
                    ends.append(start)
                    aim=boxes[pic][k]+rec['uv'[k]]*(boxes[pic][k+2]-boxes[pic][k])
                    if abs(aim-tip)>1:
                        raise ValueError
                x,y,r,b=boxes[n]
                if nodes[n].find("p:spPr/a:prstGeom[@prst='rect']",NS) is not None:
                    gap=math.hypot(max(x-ends[0],0,ends[0]-r),max(y-ends[1],0,ends[1]-b))
                else:
                    gap=math.dist(ends,[center(n,0),center(n,1)])-(r-x)/2
                if abs(gap-3)>1:
                    raise ValueError
                linked.add(t)
            except (KeyError,ValueError,TypeError,AttributeError,IndexError):
                yield issue('leader_target',fix='引线须从本行编号指到登记图内落点。移动或裁图后重新定位')
        if not linked or linked!=set(attached) or (structure=='locate' and (linked!=loose or len(linked)<2)):
            yield issue('unmapped_note',fix='每个局部说明都须有对应的 point_to，整图解读用 notes')


    if structure in ('notes','locate','rows') and not valid and not prose:
        yield issue('empty_note_content',fix='题签、编号下要有对应的判断、条件或读数')
    if structure in ('notes','rows','locate','focus') and len(attached)>=2:
        sequence=sorted(attached,key=lambda i:boxes[i][1])
        if max(boxes[i][0] for i in sequence)-min(boxes[i][0] for i in sequence)<=1:
            for j,i in enumerate(sequence):
                ceiling=boxes[sequence[j+1]][1] if j+1<len(sequence) else 540
                members=[k for k in prose if boxes[i][1]<boxes[k][1]<ceiling and
                         boxes[i][0]-5<=center(k,0)<=boxes[i][2]+5]
                if not members:
                    yield issue('empty_numbered_row',shape=i,fix='编号与解释逐行配对，核对缺项或错行')
                elif len(members)==1:
                    k=members[0]
                    if roles[k]=='body' and abs(boxes[k][0]-boxes[i][0])>2:
                        yield issue('row_indent',shapes=[i,k],fix='同类行下方正文和标题使用相同左缘')
    for fig,side,pair in flat_sidebars(nodes,roles,boxes):
        yield issue('flat_sidebar',figure=fig,side=side,shapes=pair,
                    fix='主图旁多段长解释缺少就近区分。按分问重组，或将各自对象、条件作真实段首加粗，或用对应组题、分隔线。保留必要限定，勿只换结构名或项目符号。')
    def framed_reading(i):
        # Plain labels in readings(..., pale=False, framed=True) already have
        # a boundary. Require exactly one aligned value below each label.
        if i not in ids('group') or structure!='focus':
            return False
        owned=[f for f in frames if inside(i,f)]
        if len(owned)!=1:
            return False
        f=owned[0]
        if any(not apart(f,j) for j in frames-{f}):
            return False
        members={k for k in media|groups|numbers|prose|pale if inside(k,f)}
        values=members & ids('result')
        if len(values)!=1 or members!={i}|values:
            return False
        v=next(iter(values))
        return (boxes[i][3]<=boxes[v][1] and
                all(abs(center(k,0)-center(f,0))<=.5 for k in (i,v)) and
                all(object_text(nodes[k]).strip() for k in (i,v)))

    def marked(i):
        if framed_reading(i):
            return True
        if i in labels|ids('gradient_label') or nodes[i].find('.//a:buChar',NS) is not None:
            return True
        return any(0<=boxes[i][0]-boxes[j][2]<=42 and abs(center(i,1)-center(j,1))<=10 for j in numbers)
    def separated(pool):
        if len(pool)<2:
            return True
        for axis in (0,1):
            for left,right in split(pool,axis):
                for d in dividers:
                    pos=center(d,axis)
                    if (max(boxes[i][axis+2] for i in left)<=pos<=min(boxes[i][axis] for i in right)
                        and all(boxes[d][1-axis]<=center(i,1-axis)<=boxes[d][3-axis] for i in pool)
                        and separated(left) and separated(right)):
                        return True
        return False
    lines=ids('body','short_body')
    simple_items=len(lines)>=2 and all(nodes[i].find(".//a:buChar[@char='Ø']",NS) is not None for i in lines)
    if simple_items and structure in ('rows','notes') and not loose:
        for i in lines:
            for j in lines:
                if i<j and 1<abs(boxes[i][0]-boxes[j][0])<60:
                    yield issue('bullet_alignment',shapes=[i,j],fix='同列短项统一项目符号和文字左缘')
    if structure in ('rows','notes','locate') and len(loose|pale)<2 and not valid and not simple_items:
        yield issue('missing_row_titles',fix=('单张原生表按行列查阅且只附一段说明，用 focus。表外另有分项则保留 rows 并分组'
            if media==ids('table') and len(media)==1 else '多项解读用编号组题、填充签或分隔线分组'))
    if structure.startswith('open:') and media and len(lines)>=2 and not (groups or pale or numbers or dividers or frames or simple_items):
        yield issue('open_bare_notes',fix='主图配多项解释须有可辨标记。共享图注用图题角色，单项说明按实际编辑单元组织')
    if structure=='focus' and media and len(ids('body','short_body'))>=2 and not (groups or pale or numbers or dividers or panels):
        body=ids('body','short_body')
        if not all(nodes[i].find('.//a:buChar',NS) is not None or nodes[i].find('.//a:buAutoNum',NS) is not None for i in body):
            yield issue('bare_explanations',fix='多条独立解读逐项标明关系。简短同层项用原生项目符号，复杂内容按 notes 或 locate')
    if structure in ('notes','locate') and not media:
        yield issue('missing_main_exhibit')
    if len(loose)>=2 and not valid and not (structure=='flow' and arrows):
        if attached and len(attached)!=len(loose) and structure in ('notes','rows','locate') and not all(map(marked,loose)):
            yield issue('inconsistent_numbering',fix='同一列编号与标题逐行对应。不得用分隔线掩盖单行漏号')
        if not all(map(marked,loose)) and not separated(loose):
            if media or not structure.startswith('open:'):
                yield issue('unstructured_groups',groups=sorted(loose),
                            fix='多项旁注用 numbered 或逐项填充签，或按联合边界设 divider。独立证据用 p.panel')
    if not media and not (simple_items or pale or labels or arrows or dividers or numbers or structure.startswith('open:') or (loose and all(map(marked,loose)))):
        yield issue('bare_body',fix='标明真实层级。纯文字开放页写 open:具体读序与归属')


# Flow geometry, evaluated separately from scientific meaning.
from template_guard import objects,object_identity
from strict_delivery import box_pt
from math import hypot

def anchor(b,edge):
    x,y,w,h=b
    return {'left':(x,y+h/2),'right':(x+w,y+h/2),'top':(x+w/2,y),'bottom':(x+w/2,y+h)}[edge]

def route_points(o):
    g=o.find('p:spPr/a:prstGeom',NS)
    tr=o.find('p:spPr/a:xfrm',NS)
    if g is None or tr is None:return
    kind=g.get('prst','')
    if kind in ('line','straightConnector1'):n=1
    elif re.fullmatch('bentConnector[2-5]',kind):n=int(kind[-1])
    else:return
    off=tr.find('a:off',NS);ext=tr.find('a:ext',NS)
    if off is None or ext is None:return
    x,y,w,h=(int(v.get(k))/12700 for v,k in [(off,'x'),(off,'y'),(ext,'cx'),(ext,'cy')])
    cx,cy=x+w/2,y+h/2
    if tr.get('flipH') in ('1','true'):w=-w
    if tr.get('flipV') in ('1','true'):h=-h
    angle=math.radians(int(tr.get('rot','0'))/60000)
    c,s=math.cos(angle),math.sin(angle)
    def world(u,v):
        a,b=w*(u-.5),h*(v-.5)
        return cx+c*a-s*b,cy+s*a+c*b
    xy=[0.,0.]
    pts=[world(*xy)]
    for i in range(n-1):
        val=1.
        if i<n-2:
            el=g.find(f"a:avLst/a:gd[@name='adj{i+1}']",NS)
            if el is None:val=.5
            else:
                m=re.fullmatch(r'val\s+(-?\d+)',el.get('fmla',''))
                if not m:return
                val=int(m[1])/100000
        xy[i%2]=val
        pts.append(world(*xy))
    pts.append(world(1,1))
    return pts

def ends(o):
    pts=route_points(o)
    if pts:return pts[0],pts[-1]


def check_flow_styles(nodes,roles,n):
    """Check rendered geometry rather than assuming declared connector types are safe."""
    from strict_delivery import pale_geometry
    stages=set()
    for key,role in roles.items():
        o=nodes[key]
        if role=='flow_arrow':
            tr=o.find('p:spPr/a:xfrm',NS)
            if tr is not None and int(tr.get('rot','0'))%5400000:
                yield dict(slide=n,kind='strict_diagonal_arrow',shape_id=key,fix='粗箭头横平竖直，先调节点中心')
        if role!='connector':continue
        for el in o.findall('p:nvCxnSpPr/p:cNvCxnSpPr/*',NS):
            if el.tag.rsplit('}',1)[-1] in ('stCxn','endCxn') and el.get('id','').isdigit():
                stages.add(int(el.get('id')))
        pts=route_points(o)
        if pts and any(min(abs(a-x),abs(b-y))>.001 for (x,y),(a,b) in zip(pts,pts[1:])):
            yield dict(slide=n,kind='strict_diagonal_connector',shape_id=key,fix='先对齐节点中轴；错层用一个原生折角连接符')
    for key,role in roles.items():
        if (role=='pale_label' or (key in stages and role=='pale_long_label')) and (
                role!='pale_label' or pale_geometry(nodes[key])!=('roundRect','val 50000')):
            yield dict(slide=n,kind='strict_short_label_ends',shape_id=key,fix='浅色短签用 pale_label，保持两端完整半圆')


def flow_checks(nodes,roles,plan,n):
    if plan.get('category_grids'):
        from evidence_parts import check_category_grids
        yield from check_category_grids(nodes,roles,plan['category_grids'],n)
    boxes={k:box_pt(o) for k,o in nodes.items()}
    for frame,badge in plan.get('edge_badges',[]):
        f,b=boxes.get(frame),boxes.get(badge)
        if (not f or not b or roles.get(frame)!='frame' or roles.get(badge)!='dark_label'
                or nodes[badge].find("p:spPr/a:prstGeom[@prst='ellipse']",NS) is None
                or abs(b[2]-b[3])>.25 or hypot(b[0]+b[2]/2-f[0],b[1]+b[3]/2-f[1]-f[3]/2)>.25):
            yield dict(kind='edge_badge_alignment',slide=n,shape=badge,fix='圆号中心应对准框左边中点')
    for mark,line,side,x,y in plan.get('elbow_notes',[]):
        box=boxes.get(mark)
        points=route_points(nodes[line]) if line in nodes else None
        start=anchor(box,side) if box and side in ('left','right','top','bottom') else None
        turn=(start[0],y) if start and side in ('top','bottom') else (x,start[1]) if start else None
        if (not start or not points or len(points)!=3 or roles.get(line)!='leader'
                or any(math.dist(a,b)>.25 for a,b in zip(points,(start,turn,(x,y))))
                or nodes[line].find("p:spPr/a:ln/a:tailEnd[@type='triangle']",NS) is None):
            yield dict(kind='elbow_note_alignment',slide=n,shape=line,fix='从定位框边中点沿一根肘形箭头指到说明旁，移动后重新定位')
    for a,b in plan.get('stage_outputs',[]):
        if roles.get(a)=='pale_long_label':
            yield dict(kind='strict_short_label_ends',slide=n,shape_id=a,fix='阶段短签改用 pale_label')
        u,v=boxes.get(a),boxes.get(b)
        if not u or not v or abs(u[0]+u[2]/2-v[0]-v[2]/2)>.25 or v[1]<u[1]+u[3]+5.34 or any(
            p.get('algn')!='ctr' for p in nodes[b].findall('p:txBody/a:p/a:pPr',NS)) or nodes[b].find('p:txBody/a:p/a:pPr',NS) is None:
            yield dict(kind='stage_output_alignment',slide=n,pair=[a,b],fix='说明同阶段框水平居中并留出净距')
    for path in plan.get('flow_paths',[]):
        def correct():
            a,b=path['source'],path['target']
            if not boxes.get(a) or not boxes.get(b) or len(path['lines'])!=1:return False
            key=path['lines'][0]
            if roles.get(key)!='connector':return False
            for code,target in [('st',a),('end',b)]:
                ref=nodes[key].find('p:nvCxnSpPr/p:cNvCxnSpPr/a:'+code+'Cxn',NS)
                if ref is None or ref.get('id')!=str(target):return False
            prev=anchor(boxes[a],path['exit'])
            for i,k in enumerate(path['lines']):
                pair=ends(nodes[k]) if k in nodes else None
                if not pair or hypot(pair[0][0]-prev[0],pair[0][1]-prev[1])>.5:return False
                prev=pair[1]
                for tag in ('head','tail'):
                    end=nodes[k].find('p:spPr/a:ln/a:'+tag+'End',NS)
                    tip=end is not None and end.get('type','none')!='none'
                    if tip!=(tag=='tail' and i==len(path['lines'])-1):return False
            x,y=anchor(boxes[b],path['entry'])
            return hypot(prev[0]-x,prev[1]-y)<=.5
        if not correct():
            yield dict(kind='broken_flow_path',slide=n,path=path,fix='每条路径用一个原生连接符，检查两端绑定和末端箭头')
    labels={'dark_label','pale_label','pale_long_label','summary_label'}
    for k,o in nodes.items():
        if roles.get(k) not in labels:continue
        for p in o.findall('p:txBody/a:p',NS):
            pr=p.find('a:pPr',NS)
            if pr is None or pr.get('algn')!='ctr' or o.find("p:txBody/a:bodyPr[@anchor='ctr']",NS) is None:
                yield dict(kind='label_alignment',slide=n,shape=k,fix='题签内文字必须水平和垂直居中')
                break

def intersects(pair,r):
    # Liang-Barsky clipping against the interior of a single non-space glyph.
    (x,y),(u,v)=pair
    lo,hi=0.,1.
    for base,step,left,right in ((x,u-x,r[0],r[2]),(y,v-y,r[1],r[3])):
        if abs(step)<1e-8:
            if not left<base<right:return False
        else:
            a,b=sorted(((left-base)/step,(right-base)/step))
            lo=max(lo,a);hi=min(hi,b)
            if lo>=hi:return False
    return True

def flow_crossings(root,page,n,roles=None):
    nodes={int(object_identity(e).get('id')):e for e in objects(root)}
    links={k:route_points(o) for k,o in nodes.items() if o.tag.endswith('}cxnSp') and
           (roles is None or roles.get(k) in ('leader','connector'))}
    links={k:v for k,v in links.items() if v}
    if not links:return
    scale=540/page.rect.height
    for block in page.get_text('rawdict',flags=0)['blocks']:
        for row in block.get('lines',[]):
            chars=[ch for span in row['spans'] for ch in span.get('chars',[]) if ch['c'].strip()]
            if not chars:continue
            for k,points in links.items():
                for ch in chars:
                    x,y,r,b=[v*scale for v in ch['bbox']]
                    dx=(r-x)*.16;dy=(b-y)*.20
                    if any(intersects(pair,(x+dx,y+dy,r-dx,b-dy)) for pair in zip(points,points[1:])):
                        yield dict(kind='line_crosses_text',slide=n,shape=k,text=''.join(c['c'] for c in chars)[:64],fix='连接线穿过实排字区，移线或移字后重导')
                        break

def diagnose(pptx,pdf):
    import pymupdf
    from pptx import Presentation
    d=Presentation(pptx)
    if abs(d.slide_width.pt-960)>.1 or abs(d.slide_height.pt-540)>.1:raise ValueError('仅检查 960 × 540 pt 同版文件')
    with pymupdf.open(pdf) as doc:
        slides=[s for s in d.slides if s._element.get('show','1') not in ('0','false')]
        if len(doc)!=len(slides):raise ValueError('放映页与 PDF 数目不一致')
        for n,(sl,page) in enumerate(zip(slides,doc),1):
            yield from flow_crossings(sl._element,page,n)
            shapes=list(sl.shapes)
            for o in shapes:
                if not o.has_text_frame or not o.text.strip():continue
                if not box_pt(o._element):continue
                x,y,w,h=box_pt(o._element)
                if y<110:continue
                for bg in shapes:
                    if bg is o or not bg.has_text_frame:continue
                    if bg._element.find('p:spPr/a:solidFill',NS) is None:continue
                    if not box_pt(bg._element):continue
                    l,t,b,f=box_pt(bg._element)
                    if not bg.text.strip() and min(x+w,l+b)-max(x,l)>.9*w and min(y+h,t+f)-max(y,t)>.9*h:
                        yield dict(kind='separate_label_text',slide=n,text=o.text,base=bg.shape_id)
                    if bg.text.strip() and 0<=y-t-f<=12 and abs(x+w/2-l-b/2)<=6 and o.width<=bg.width*1.15 and o.text_frame.paragraphs[0].alignment!=2:
                        yield dict(kind='review_under_label',slide=n,text=o.text,title=bg.text)
if __name__=='__main__':
    import argparse,json
    ap=argparse.ArgumentParser(description='用同版 PDF 辅查 PPTX 的逐页层级')
    ap.add_argument('pptx')
    ap.add_argument('pdf')
    args=ap.parse_args()
    print(json.dumps(list(diagnose(args.pptx,args.pdf)),ensure_ascii=False,indent=1))

