"""Review actual figure details, highlighted rows and explicit series colours."""
import re

def detail_cues(slide,plan):
    """Ask for specific readbacks on real insets. Picture pixels are not OCR evidence."""
    regions=plan.get('region_links',[])
    zooms=plan.get('zoom_pairs',[])
    if not regions and not zooms:return
    groups={}
    for source,mark,(l,t,r,b) in regions:
        groups.setdefault((source,round(l,3),round(r,3)),[]).append(mark)
    for z in zooms:
        l,t,w,h=z['bounds']
        groups.setdefault((z['overview'],round(l,3),round(l+w,3)),[]).append(z['detail'])
    paired=next((ids for ids in groups.values() if len(ids)>1),None)
    if paired:
        yield dict(kind='shared_interval',ids=paired,message='核对并读局部的参照、尺度和裁边。')



def _chart_palette(chart):
    """Map explicit, unambiguous bar fills. Ignore theme colours and inferred labels."""
    colours={}
    for bar in chart._chartSpace.xpath('.//c:barChart'):
        series=bar.xpath('./c:ser')
        for ser in series:
            pts=ser.xpath('./c:dPt')
            if len(series)>1 and not pts:
                labels=ser.xpath('./c:tx/c:v/text() | ./c:tx/c:strRef/c:strCache/c:pt/c:v/text()')
                if len(labels)==1:colours.setdefault(labels[0],set()).update(ser.xpath('./c:spPr/a:solidFill/a:srgbClr[not(*)]/@val'))
            elif len(series)==1 and len(pts)>=2:
                labels={a.get('idx'):v[0] for a in ser.xpath('./c:cat//c:pt') if (v:=a.xpath('./c:v/text()'))}
                for point in pts:
                    index=point.xpath('./c:idx/@val')
                    label=labels.get(index[0]) if index else None
                    if label:colours.setdefault(label,set()).update(point.xpath('./c:spPr/a:solidFill/a:srgbClr[not(*)]/@val'))
    return {k:next(iter(v)).upper() for k,v in colours.items() if len(v)==1 and len(k.strip())>=2 and not k.isnumeric()}


def first_read(deck,plans=None):
    return read_sequence((n,slide,(plans or {}).get(str(n),{})) for n,slide in enumerate(deck.slides,1))


def read_sequence(entries):
    """Use the real reading order, including either branch of a paired preview."""
    def tidy(s):return ''.join(s.split())
    def highlights(a):
        for run in (a._tc if hasattr(a,"_tc") else a._element).xpath('.//a:r'):
            colors=run.xpath('./a:rPr/a:solidFill/a:srgbClr/@val')
            if not colors or not re.fullmatch('[0-9A-Fa-f]{6}',colors[0]):continue
            r,g,b=bytes.fromhex(colors[0])
            if r-max(g,b)>55 and r>=145:
                yield ''.join(run.xpath('./a:t/text()'))
    views=[]
    palettes=[]
    for n,slide,plan in entries:
        plan=plan or {}
        hidden=slide._element.get('show') in ('0','false')
        # Shape properties traverse the underlying XML. Reuse only within
        # this read, never across slides, edits or presentation objects.
        named=[]
        for shape in slide.shapes:
            top=shape.top
            if (top is None or top.pt<60) and not shape.has_table:continue
            name=shape.name
            if not name.startswith('source_'):named.append((name,shape))
        words=[(name,a) for name,a in named if a.has_text_frame]
        def text(prefix):
            return ' '.join(a.text for name,a in words if name.startswith(prefix))
        title=text(('heading_','lead_')) or (plan or {}).get('research',{}).get('title','')
        if not title:title=next((a.text.strip() for a in slide.shapes if a.has_text_frame and a.text.strip() and a.top is not None and a.top.pt<60),'')
        summary=text('summary_label_')
        if not title and not any(a.has_table for _,a in named) and not plan:continue
        contexts=[(k,tidy(t)) for k,t in [('总述',title),('收束',summary)] if t]
        prose=('body_','short_body_','group_','local_result_')
        tables=[a for _,a in named if a.has_table]
        charts=[a for _,a in named if a.has_chart]
        red=[(a.shape_id,''.join(highlights(a))) for name,a in words if name.startswith(prose)]
        red=[(k,v) for k,v in red if v.strip()]
        risks=[]
        def watch(kind,msg,objects=()):
            risks.append(dict(kind=kind,message=msg,ids=[a.shape_id for a in objects]))
        if plan:
            risks.extend(detail_cues(slide,plan))
        marked=[];cells=[]
        by_id={a.shape_id:a for _,a in named}
        gaps=[]
        for col in plan.get('sentence_columns',[]):
            if not col.get('ids') or len(col.get('box',[]))!=4:continue
            x,y,w,h=col['box']
            first=by_id.get(col['ids'][0])
            last=by_id.get(col['ids'][-1])
            if first is None or last is None or None in (first.top,last.top,last.height):continue
            for name,a in words:
                if (name.startswith(('dark_label_','pale_long_label_','group_')) and None not in (a.left,a.width,a.height) and
                    abs(a.left.pt+a.width.pt/2-x-w/2)<1 and -.5<=y-a.top.pt-a.height.pt<=20):
                    gaps.append(f'{a.text} {first.top.pt-a.top.pt-a.height.pt:.1f} / {y+h-last.top.pt-last.height.pt:.1f}')
                    break
        if gaps:watch('title_gap','题签到首段框 / 末段框到分配区底部（pt）　'+'、'.join(gaps)+'。看留白是否割裂内容，段落里的关键变化能否直接对读。')
        pics=[a for _,a in named if int(a.shape_type)==13]
        located=any(plan.get(k) for k in ('region_links','zoom_pairs','callout_pairs','picture_rows'))
        if pics and red and not located:
            watch('picture_focus','正文强调「'+'、'.join(v for _,v in red)+'」。就地核对图文顺序、落点与参照，推算值核对输入与算法。',pics)
        for a in tables:
            t=a.table
            rows=[list(r.cells) for r in t.rows]
            if not rows:continue
            header=plan.get('table_marks',{}).get(str(a.shape_id),{}).get('header')
            spots=[]
            for i,row in enumerate(rows,1):
                for j,c in enumerate(row,1):
                    value=''.join(highlights(c)).strip()
                    if not value:continue
                    pos=f'对象{a.shape_id} 第{i}行第{j}列'
                    if i==1 and header is not False:
                        loc='表头' if header else '首行'
                        if i<len(rows) and j<=len(rows[1]):
                            watch('first_row',f'{pos} {loc}「{value}」标红，下一行同列为「{rows[1][j-1].text}」。核对标记对象及表头计数。',[a])
                    else:
                        loc=row[0].text
                        if header is not False and j>1 and j<=len(rows[0]):loc+=' × '+rows[0][j-1].text
                        if tidy(row[0].text) not in spots:spots.append(tidy(row[0].text))
                    cells.append(f'{pos} {loc}「{value}」')
            marked.extend(spots)
            keys=[tidy(row[0].text) for row in rows[int(header is not False):] if row]
            if not spots or not all(keys) or len(keys)!=len(set(keys)) or any(k!=j and k in j for k in keys for j in keys):continue
            fields={'模型','组别','类别','名称','单位','方法','编号','条件','方案','指标','参数','样本','变量','项目','对象','数值'}
            def named_alias(label,claim):
                for token in re.findall(r'[（(]([a-zA-Z][A-Za-z0-9._+-]{2,})[）)]',label):
                    if re.search(r'(?<![A-Za-z0-9])'+re.escape(token)+r'(?![A-Za-z0-9])',claim,re.I):
                        return True
                return False
            for label,claim in contexts:
                mentioned=[k for k in keys if len(k)>=2 and k not in fields and re.search(
                    (r'(?<![\d.])' if k[0].isdigit() else '')+re.escape(k)+(r'(?![\d.])' if k[-1].isdigit() else ''),claim)]
                # A conclusion can legitimately name the comparator rather than the highlighted result.
                # Flag a switch within the same numbered series, not every mention of a different name.
                if label=='收束' and not any(re.search(r'\d',k) and re.sub(r'\d+','#',k)==re.sub(r'\d+','#',s)
                                           for k in mentioned for s in spots):continue
                if mentioned and set(mentioned).isdisjoint(spots) and not any(named_alias(k,claim) for k in spots):
                    watch('row_focus',f'{label}提到「{"、".join(mentioned)}」，表内标红行是「{"、".join(spots)}」。对照原件核实对象和基准。',[a])
        for a in ([] if hidden else charts):
            palette=_chart_palette(a.chart)
            if len(palette)>=2:
                for other,known in reversed(palettes):
                    shared=palette.keys() & known.keys()
                    if other==n or len(shared)<2:continue
                    changed=sorted(k for k in shared if palette[k]!=known[k])
                    if changed:
                        watch('chart_palette',f'第{other}页和本页都比较同一组对象，「{"、".join(changed[:3])}」用色变化。核对类别与系列互换后的图例，若仍指同一对象就沿用原色。',[a])
                    break
                palettes.append((n,palette))
        aims=[]
        for ref in plan.get('research',{}).get('required',{}).get('outline',[]):
            intent=ref.get('plan',{})
            aim=intent.get('relation')
            if aim and aim not in (intent.get('subject'),title,summary):aims.append('预期读法　'+aim)
            elif intent.get('content') and intent['content'] not in (title,summary,intent.get('subject')):
                aims.append('提纲判断　'+intent['content'])
        if plan.get('intent',{}).get('layout'):aims.append('构图意图　'+plan['intent']['layout'])
        # Compare the author's intention with the saved objects, without inferring meaning from keywords.
        columns=plan.get('sentence_columns',[])
        if len(pics)==1 and not (red or located) and len(columns)==1 and len(columns[0].get('ids',[]))>1:
            notes=[by_id.get(k) for k in columns[0]['ids']]
            if notes and all(a is not None and a.has_text_frame and a.top is not None for a in notes):
                order=' / '.join(re.split('[，。；]', ' '.join(a.text.split()),1)[0] for a in sorted(notes,key=lambda a:a.top))
                watch('picture_order',f'说明自上而下「{order}」。逐项指回投影图，若视线交错就对齐位置或同号回指。',pics+notes)
        if plan.get('research',{}).get('kinds')==['rows']:
            labels=[a for k,a in words if k.startswith(('pale_label_','dark_capsule_'))]
            if labels:
                actual='、'.join(a.text for a in sorted(labels,key=lambda a:a.top))
                role='阶段' if labels[0].name.startswith('dark_capsule_') else '条件'
                headers=' / '.join(a.text for k,a in words if k.startswith(('dark_label_','pale_long_label_')))
                watch('row_role',f'「{headers}」首列按{role}排「{actual}」。核对阶段与条件，横读有无串行，推导能否就地代入。',labels)
        if pics and aims and not (located or tables or charts):
            from content_probe import _NOTE_NUMBER,norm
            body=' '.join(a.text for k,a in words if not k.startswith(('heading_','lead_')))
            present=set(_NOTE_NUMBER.findall(norm(body)))
            missing=[v for v in dict.fromkeys(_NOTE_NUMBER.findall(norm(text(('heading_','lead_')))))
                     if ('.' in v or '%' in v) and v not in present]
            if missing:
                watch('figure_value','总述中的「'+'、'.join(missing)+'」未在其余顶层正文中找到。核对图上读数、计算或原文报告值。',pics)
        views.append(dict(slide=n,claim=title,emphasis=red,rows=marked,summary=summary,risks=risks,cells=cells,aims=aims))
    return views


def readback(views):
    for v in views:
        details=list(v['aims'])
        if v['cells']:details.append('标红　'+'、'.join(v['cells']))
        if v['emphasis'] and not any(r['kind']=='picture_focus' for r in v['risks']):details.append('正文强调　'+' / '.join(f'{s}（对象{k}）' for k,s in v['emphasis']))
        if v['summary']:details.append('收束　'+v['summary'])
        details.extend(r['message'] for r in v['risks'])
        if details:
            yield f"第{v['slide']}页　{v['claim']}"+''.join('\n- '+s for s in details)


def reading_review(deck,out,report,plans=None):
    from pathlib import Path
    views=first_read(deck,plans)
    report['reading_watch']=[dict(slide=v['slide'],**r) for v in views for r in v['risks']]
    if not views:return
    path=Path(out,'reading-review.md')
    path.write_text('# 实页对证\n\n'+'\n\n'.join(readback(views))+'\n','utf8')
    print('逐页核对判断、实际强调与参照',path)
    for r in report['reading_watch']:print('放映复看',r['slide'],r['message'])
