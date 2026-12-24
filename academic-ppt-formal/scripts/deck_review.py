"""Structural checks on the actual deck; no reliance on slide factory names."""
from pathlib import Path
from collections import defaultdict
from pptx import Presentation
import json,math,re
from file_records import digest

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

def inventory(path):
    deck=path if hasattr(path,'slides') else Presentation(path)
    W,H=deck.slide_width,deck.slide_height
    rows={}
    for n,page in enumerate(deck.slides,1):
        if page._element.get('show') in ('0','false'):continue
        if n==1 and cover_fields(page):continue
        shapes=list(page.shapes)
        words=[a for a in shapes if a.has_text_frame and a.text.strip()]
        title=next((a.text.strip() for a in words if a.top<.12*H),'')
        body=[a for a in shapes if .20*H<=a.top<.92*H]
        text=[a for a in body if a.has_text_frame and a.text.strip()]
        art=[a for a in body if int(a.shape_type) in (3,6,13,19) and a.width*a.height>.035*W*H]
        if not art and len(text)<2:continue
        if title=='文献导读' and n==2:continue
        if not title:title=next((a.text.strip() for a in words),'')
        if len(art)==1:
            a=art[0]
            pos=(a.left+a.width/2)/W
            side='左' if pos<.40 else '右' if pos>.60 else '中'
            opposite=[b for b in text if (b.left+b.width/2)/W>(.53 if side=='左' else 2)
                      or side=='右' and (b.left+b.width/2)/W<.47]
            if a.has_table:family='单表'
            elif int(a.shape_type)==13 and len(opposite)>=3:family='单图配多段旁注'
            else:family='单个'+str(int(a.shape_type))+side
        elif art:
            # Separate vertical stacks, horizontal strips and other composites.
            xs=[(a.left+a.width/2)/W for a in art]
            ys=[(a.top+a.height/2)/H for a in art]
            axis='横排' if max(ys)-min(ys)<.13 else '纵排' if max(xs)-min(xs)<.15 else '混排'
            family='组合'+axis+str(sorted(int(a.shape_type) for a in art))
        else:family='文字或小图'
        # A caption strip plus a single illustration remains the same reading task after a move.
        if len(art)==1 and int(art[0].shape_type)==13 and any(a.name.startswith('summary_label_') for a in text) and not any(int(a.shape_type)==9 for a in body):
            family='单图固定归纳'
        anchors=[a.text.strip() for a in text]
        for obj in body:
            if obj.has_table:anchors.extend(c.text.strip() for c in obj.table.iter_cells())
            if obj.has_chart:
                for plot in obj.chart.plots:
                    anchors.extend(str(cat.label) for cat in getattr(plot,'categories',()))
        rows[str(n)]=dict(title=title,structure=family,visible=anchors)
    return rows

def complete(v):
    return isinstance(v,str) and len(v.strip())>=4

def cloned(item):
    title=item.get('title','')
    q=re.sub(r'[？?。\s]','',str(item.get('question','')))
    return bool(title) and q in [prefix+re.sub(r'\s','',title) for prefix in ('如何理解','为什么要','怎样实现','')]

def validate_outline(outline):
    import copy
    outline=copy.deepcopy(list(outline))
    for i,item in enumerate(outline,1):
        if not isinstance(item,dict) or not item.get('title') or not all(complete(item.get(k)) for k in ('question','evidence','layout')) or not isinstance(item.get('anchor'),str) or not item['anchor'].strip() or not isinstance(item.get('series',''),str) or not all(isinstance(x,str) and x.strip() for x in item.get('fixed',[])):
            raise ValueError(f'第{i}个正文计划需 title、question、evidence、layout 和可在正文找到的 anchor')
        if cloned(item):raise ValueError('页纲复述页眉。新稿请以 research.page 直接提供证据和关系。')
    return outline

def repetition(rows,total=None):
    buckets=defaultdict(list)
    for n,row in rows.items():buckets[row['structure']].append(n)
    flags={}
    for key,ids in buckets.items():
        if key.startswith('组合') and len(ids)<4:continue
        run=any(int(b)-int(a)==2 for a,b in zip(ids,ids[2:]))
        if (total or len(rows))>=5 and (run or len(ids)>=max(3,math.ceil((total or len(rows))*.45))):
            flags[key]=ids
    return flags

def series_valid(rows,plans,ids):
    """Only actual visible references and distinct conditions justify a controlled series."""
    if len(ids)<2:return False
    first=plans.get(ids[0],{})
    fixed=first.get('fixed',[])
    series=first.get('series','')
    if not series or len(set(fixed))<2:return False
    def shown(n,value):
        return bool(value) and any(value.strip() in text for text in rows[n]['visible'])
    for n in ids:
        item=plans.get(n,{})
        if item.get('series')!=series or item.get('fixed')!=fixed:return False
        if not all(shown(n,t) for t in fixed):return False
        if any(shown(m,item.get('anchor',''))!=(m==n) for m in ids):return False
    return True

def verify_content(rows,plans,total=None):
    if not plans and len(rows)<5:return []
    missing=[];groups=defaultdict(list)
    for n,row in rows.items():
        item=plans.get(n,{})
        if item.get('series'):groups[item['series']].append(n)
        if item.get('fact'):
            if row['title']!=item['title']:missing.append(n)
            continue
        anchor=item.get('anchor','')
        if (cloned(item) or not all(complete(item.get(k)) for k in ('question','evidence','layout'))
                or item.get('title')!=row['title'] or not anchor or not any(anchor.strip() in v for v in row['visible'])):
            missing.append(n)
    errors=[]
    if missing:errors.append('页纲复述标题、缺制作依据或未找到正文锚点：'+','.join(missing))
    for name,ids in groups.items():
        if len(rows)==2 and len(ids)==2 and plans[ids[0]].get('fact') and plans[ids[0]]['fact']==plans[ids[1]].get('fact') and all(plans[i].get('trial') for i in ids):continue
        if len(ids)>1 and not series_valid(rows,plans,ids):
            errors.append(f'{name} 第 {", ".join(ids)} 页未找到共同读数或各页独有的可见条件')
    return errors

def physical_pattern(slide,width,height):
    # Keep a second reading independent of role names, page factories, colors and row count.
    body=[a for a in slide.shapes if .20*height<=a.top<.94*height]
    large=[a for a in body if a.width*a.height>.025*width*height]
    if any(a.has_chart or int(a.shape_type)==6 for a in large):return ''
    if any(a.has_table for a in large):
        if any(int(a.shape_type)==13 for a in large):return ''
        return '整表加分栏解释' if sum(a.has_text_frame and bool(a.text.strip()) and a.width<width*.55 for a in body)>=4 else '整表'
    pics=[a for a in large if int(a.shape_type)==13]
    if pics:
        if len(pics)!=1:return ''
        pic=pics[0]
        # An annotation needs a real anchor on the picture. An outside frame is not one.
        for a in body:
            if a is pic:continue
            x,y=a.left+a.width/2,a.top+a.height/2
            inside=pic.left<x<pic.left+pic.width and pic.top<y<pic.top+pic.height
            if inside and a.width<pic.width*.85 and (a.has_text_frame and a.text.strip() or a._element.xpath('.//a:prstGeom[@prst="ellipse"]')):return ''
            if int(a.shape_type)==9 and any(pic.left<u<pic.left+pic.width and pic.top<v<pic.top+pic.height for u,v in [(a.begin_x,a.begin_y),(a.end_x,a.end_y)]):return ''
        return '单图配外置说明'
    cols=[]
    for a in sorted(body,key=lambda a:a.left):
        if not a.has_text_frame or not a.text.strip() or a.width>.60*width:continue
        x=(a.left+a.width/2)/width
        y=(a.top+a.height/2)/height
        col=next((ys for cx,ys in cols if abs(cx-x)<.034),None)
        if col is None:cols.append((x,[y]))
        else:col.append(y)
    dense=[ys for x,ys in cols if len(ys)>=3]
    if len(dense)>=3 and sum(all(any(abs(y-z)<.05 for z in ys) for ys in dense[1:3]) for y in dense[0])>=3:
        return '多栏逐行排布'
    return ''

def paired_sections(slide,W,H):
    # Detect the actual two framed evidence regions; ignore function names and tag styles.
    objects=[s for s in slide.shapes if s.top is not None and .19*H<s.top<.94*H]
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
                return '图像'
            if any(int(s.shape_type) in (3,6,13,19) for lane in lanes for s in lane):return '示意'
            bottom=max(f.top+f.height for f in (left,right))
            tail=[s for s in objects if s.top>=bottom and s.width>.65*W and s.has_text_frame and s.text.strip()]
            def reaches_result(frame):
                # A vertical transfer has to span the gap under this particular source.
                dest=tail[0].top
                for s in objects:
                    down=s._element.xpath('./p:spPr/a:prstGeom[@prst="downArrow"]')
                    if down:
                        x=u=s.left+s.width/2
                        y,v=s.top,s.top+s.height
                    elif int(s.shape_type)==9:
                        x,y,u,v=s.begin_x,s.begin_y,s.end_x,s.end_y
                        if y>v:x,y,u,v=u,v,x,y
                    else:continue
                    if not (frame.left<=x<=frame.left+frame.width and tail[0].left<=u<=tail[0].left+tail[0].width):continue
                    if abs(y-bottom)<=.04*H and abs(v-dest)<=.04*H and v-y>=max(.018*H,.35*(dest-bottom)):
                        return True
                return False
            tail.sort(key=lambda a:a.top)
            if len(tail)>=2 and not all(reaches_result(f) for f in (left,right)):
                return '两个证据组下方有多行说明。核对读数与各组的关系。共同结果要能回指两组，独立结果应贴近各自证据。'
            return '文字'
    return ''

def composition_watch(doc):
    """Review cues only. Narrow images and open groups can be intentional."""
    watch=defaultdict(list)
    for n,sl in enumerate(doc.slides,1):
        if sl._element.get('show') in ('0','false'):continue
        kind=paired_sections(sl,doc.slide_width,doc.slide_height)
        if kind.endswith('。'):watch[kind].append(str(n))
    return dict(watch)

def visual_errors(path,plans,*,pair=False,watch=None):
    doc=path if hasattr(path,'slides') else Presentation(path)
    groups=defaultdict(list)
    rows=inventory(doc)
    for n in rows:
        kind=physical_pattern(doc.slides[int(n)-1],doc.slide_width,doc.slide_height)
        if not pair and kind=='单图配外置说明':
            slide=doc.slides[int(n)-1]
            pic=max((a for a in slide.shapes if int(a.shape_type)==13),key=lambda a:a.width*a.height)
            side=[a for a in slide.shapes if a.has_text_frame and a.text.strip() and .2*doc.slide_height<a.top<.92*doc.slide_height and (a.left+a.width<=pic.left or a.left>=pic.left+pic.width)]
            if len(side)<3:continue
            kind+='（多组旁注）' if len(side)>=4 else '（单组旁注）'
        if kind:groups[kind].append(n)
    if pair:
        if len(rows)==2 and sum(len(groups[k]) for k in ('整表','多栏逐行排布'))==2:
            return ['两案均为逐行查读，表格转置或改成分栏文字不能替代关系构图。']
        if len(rows)==2 and len(groups['单图配外置说明'])==2:
            pics=[sorted(a.image.sha1 for a in doc.slides[int(n)-1].shapes if int(a.shape_type)==13) for n in rows]
            if pics[0]==pics[1]:return ['两案均为同一原图配外置说明。换栏位和题签无效，请把转折直接对应到曲线，或拆分子图重组。']
        return []
    if watch is not None:
        watch.update(composition_watch(doc))
        for kind,ids in groups.items():
            if len(ids)>=2 and not series_valid(rows,plans,ids):watch[kind]=ids
    return []

def check(path,review=None,plans=None):
    rows=inventory(path)
    watch={}
    from relation_check import verify,topology
    raw=plans or {}
    records={n:v['research'] for n,v in (plans or {}).items() if v.get('research')}
    plans={n:v['intent'] for n,v in (plans or {}).items() if v.get('intent')}
    issues=[]
    if records:
        doc=Presentation(path)
        for n,v in records.items():
            try:
                if n not in rows:raise ValueError('未找到正文页')
                if (v['required']['regions']!=len(raw[n].get('region_links',[])) or
                    v['required']['zooms']!=len(raw[n].get('focus_rows',[])) or
                    ('native' in v['required'] and v['required']['zooms']+v['required']['native_zooms']!=len(raw[n].get('zoom_pairs',[])))):raise ValueError('缺少框选或放大对应')
                issues.extend(f'第 {n} 页 '+s for s in verify(doc.slides[int(n)-1],v))
                rows[n]['structure']='关系 '+','.join(v['kinds'])+' '+topology(v)
                plans[n]={k:w for k,w in v.items() if k not in ('objects','required')}
                if v['required'].get('trial'):plans[n]['trial']=True
            except (KeyError,ValueError,IndexError,AttributeError,TypeError) as exc:
                issues.append(f'第 {n} 页关系回读失败 {exc}')
    plan=dict(sha256=digest(path),pages=plans,repeated=repetition(rows),
              key_page='',pair_report='',pair_pages=[],choice='',tradeoff='')
    issues.extend(visual_errors(path,plans,watch=watch))
    for ids in plan['repeated'].values():
        if ids not in watch.values() and not series_valid(rows,plans,ids):
            watch['相同结构，核对各页证据和读序（起始页 '+ids[0]+'）']=ids
    plan['layout_watch']=watch
    errors=issues
    r=review or {}
    if r and r.get('sha256')!=plan['sha256']:return plan,['稿件已变，重新对照实页更新复核记录']
    errors.extend(verify_content(rows,plans))
    if len(rows)<5:return plan,errors
    if series_valid(rows,plans,list(rows)):
        if len({row['structure'] for row in rows.values()})!=1:
            errors.append('整套同题对读的结构不一致。核对共同参照，独立问题请分别构图并实排关键页两案。')
        return plan,errors
    if not r.get('pair_report'):
        errors.append('缺关键页两版实排，请提供两页同题试排稿的渲染报告')
        return plan,errors
    try:
        key=str(r['key_page'])
        if key not in rows or not isinstance(r['tradeoff'],str) or not r['tradeoff'].strip() or r['choice'] not in ('A','B'):raise ValueError('缺主问题页、选择或理由')
        source=Path(r['pair_report'])
        result=json.loads(source.read_text('utf8'))
        deck=source.parent/Path(result['file']).name
        pdf=deck.with_suffix('.pdf')
        if digest(deck)!=result['sha256'] or digest(pdf)!=result['pdf_sha256'] or result['alerts']:raise ValueError('试排文件变动或存在未解决提示')
        a,b=map(str,r['pair_pages'])
        test=inventory(deck)
        issues=visual_errors(deck,{},pair=True)
        if issues:raise ValueError(issues[0])
        if records:
            if not records.get(key,{}).get('priority'):raise ValueError('主稿与指定关键页不符')
            pair=json.loads(deck.with_suffix('.layout.json').read_text('utf8'))
            if pair['sha256']!=result['sha256']:raise ValueError('试排依据已变')
            rendered=Presentation(deck)
            for pid in (a,b):
                rec=pair['pages'][pid]['research']
                if rec['fact']!=records[key]['fact']:raise ValueError('两案或成稿材料、条件不一致')
                bad=verify(rendered.slides[int(pid)-1],rec)
                if bad:raise ValueError(' / '.join(bad))
                test[pid]['structure']='关系 '+','.join(rec['kinds'])+' '+topology(rec)
        if test[a]['title']!=rows[key]['title'] or test[b]['title']!=rows[key]['title']:raise ValueError('试排与关键页页眉不一致')
        if not records and {test[a]['structure'][:4],test[b]['structure'][:4]}<=set(['单个13','单图配多']):raise ValueError('单图换位不构成第二种组织')
        if test[a]['structure']==test[b]['structure']:raise ValueError('两案属于同一结构，改用不同证据组织方式')
        if records and 'native' in records[key]['kinds']:
            winner=pair['pages'][a if r['choice']=='A' else b]['research']
            if winner['objects']!=records[key]['objects']:
                raise ValueError('选中实图与成稿对象不一致，重新试排')
        if rows[key]['structure']!=test[a if r['choice']=='A' else b]['structure']:raise ValueError('选稿结构与交付不符')
    except (KeyError,OSError,TypeError,ValueError) as exc:
        errors.append('关键页缺可核验的两版实排或取舍记录：'+str(exc))
    return plan,errors
