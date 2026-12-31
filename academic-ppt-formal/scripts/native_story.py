"""Native page recipes for Talk.compose."""
from pathlib import Path
import json
import evidence_parts as parts
import whole_page as whole

from story_plan import art, regions

def paired_measurements(p,rows,x,y,w,h):
    """Keep the same baseline and two local readings alongside each compact figure."""
    width=(w-20)/2
    if rows[0][-2]!=rows[1][-2]:raise ValueError('同位对读须同量同序')
    for i,(name,cond,a,b,c,metric,value) in enumerate(rows):
        u=x+i*(width+20)
        frame,label=p.panel(name,u,y,width,h)
        metrics=metric if isinstance(metric,list) else [metric]
        values=value if isinstance(value,list) else [value]
        if len(metrics)!=len(values) or len(metrics) not in (1,2):raise ValueError('核对一至两组量名和读数')
        side=max(128,max(parts._text_span(m,20,True)+25 for m in metrics))
        room=h-105
        if room<84*len(metrics) or side>width-210:raise ValueError('图和读数区不足，请拆分独立判断')
        p.picture(a,u+7,y+49,width-side-26,room,original=b,panel=c)
        pitch=room/len(metrics)
        for j,pair in enumerate(zip(metrics,values)):
            parts.readings(p,[pair],u+width-side-10,y+49+(j+.5)*pitch-40,side)
        note=p.text('body',cond,u+8,y+h-47,width-16,parent=label)
        p.bottom(frame,note)

def render(p,e,base,k,role):
    d=e['content']
    v=d[k]
    box=p.area(summary=bool(d.get('summary')))
    top=box[1]
    end=top+box[3]
    if d.get('summary'):
        whole._single(d['summary'],892,24,True)
        p.summary(d['summary'])
    condition=d.get('condition')
    if k=='comparison':
        parts.comparison_rows(p,d['condition'],v,y=top,end=end,emphasize=d.get('emphasis'))
    elif k=='chart':
        whole.direct_bars(p,e['points'],condition=d['condition'],box=box,
            digits=d.get('digits',1),reference=d.get('reference'),focus=d.get('emphasis',[]))
    elif k=='sequence' and d.get('shared_axes'):
        whole.shared_plots(p,d['series'],d['axes'],kind=v,box=box,condition=condition)
    elif k=='sequence':
        whole.main_plot(p,e,kind=v,box=box,condition=condition,series=d['series'],specs=d['axes'])
    else:
        (x,y,w,h),_=whole.region(p,condition=condition,box=box)
        if k=='compose':
            for node,area in regions(v,(x,y,w,h)):component(p,node,area,e,base)
        elif k=='targets':
            span=max(parts._text_span(t[1],18) for t in v)
            side=min(397,max(310,span/2+75))
            a,b,c=art(base,d['image'])
            pic=p.picture(a,x,y,w-side-34,h,original=b,panel=c)
            pitch=(h-106)/(len(v)-1) if len(v)==3 else h/2
            rows=parts.note_rows(p,[(r[0],r[1]) for r in v],x+w-side,y+(4 if len(v)==3 else (pitch-98)/2),side,pitch,
                highlights={j:r[3] for j,r in enumerate(v,1) if len(r)>3})
            for row,r in zip(rows,v):parts.point_to(p,row,pic,*r[2],r[0])
        elif k=='groups':
            cols=[(r[0],*art(base,r[1]),r[2]) for r in v]
            if len(v)==3:
                for r,(_,area) in zip(v,regions({'cols':[{'image':r[1]} for r in v]},(x,y,w,h))):
                    component(p,dict(title=r[0],image=r[1],note=r[2],highlight=r[3] if len(r)>3 else ()),area,e,base)
            elif role=='shared':
                parts._shared_columns(p,cols,x,y,w,shared_title=d['common'],picture_height=h-179,end=end,
                    highlights=[r[3] if len(r)>3 else () for r in v])
            else:
                for j,(title,a,b,c,note) in enumerate(cols):
                    u=x+j*(w+22)/2
                    width=(w-22)/2
                    frame,label=p.panel(title,u,y,width,h)
                    p.picture(a,u+9,y+51,width-18,h-139,original=b,panel=c)
                    desc=p.text('body',note,u+6,end-80,width-12,parent=label,
                                highlight=v[j][3] if len(v[j])>3 else ())
                    p.bottom(frame,desc)
        elif k=='measurements':
            rows=[(name,cond,*art(base,img),metric,value) for name,cond,img,metric,value in v]
            if role=="parallel":paired_measurements(p,rows,x,y,w,h)
            else:parts.measurement_rows(p,rows,x,y,w,step=(h+24)/len(rows),
                value_width=284 if isinstance(rows[0][-1],list) else 188)
        elif k=='readings':
            a,b,c=art(base,d['image'])
            parts.figure_readings(p,a,d['caption'],d['metric'],v,d['notes'],
                                  original=b,panel=c,x=x,y=y,width=w,end=end)
        elif k=='stages':
            room=h-109
            if d.get('image'):
                a,b,c=art(base,d['image'])
                p.picture(a,x,y,w,room,original=b,panel=c)
            else:
                title=d['handoff']
                p.tag('section','dark_label',title,x,y+room*.32,w)
            parts.process(p,v,x,y+room+10,w)
        elif k=='matrix':
            widths=[max(parts._text_span(str(t),18,True) for t in col)+24 for col in zip(*v)]
            if sum(widths)>w:raise ValueError('表格列宽不足，按比较对象拆分')
            spare=(w-sum(widths))/len(widths)
            p.table(v,x,y,[a+spare for a in widths],h,emphasize=d.get('emphasis',()))
        elif k=='figure':
            a,b,c=art(base,v)
            p.panel(d['caption'],x,y,w,h)
            gap=52 if d.get('interpretation') else 0
            p.picture(a,x+9,y+50,w-18,h-60-gap,original=b,panel=c)
            if gap:p.text('body',d['interpretation'],x+8,end-48,w-16,center=True)
    return p


def component(p,node,area,e,base):
    x,y,w,h=area
    if 'bars' in node:
        whole._single(node['bars'],w-10,20,True)
        p.tag('section','dark_label',node['bars'],x,y,w,42)
        return whole.direct_bars(p,e['points'],condition=None,box=(x,y+42,w,h-42),digits=node.get('digits',2),local_title=True)
    if 'facts' in node:return whole.aligned_facts(p,node['facts'],box=area)
    if 'process' in node:
        if h<100:raise ValueError('流程高度不足')
        return parts.process(p,node['process'],x,y+(h-100)/2,w)
    if 'notes' in node:
        rows=node['notes']
        return parts.note_rows(p,rows,x,y+3,w,(h-110)/(len(rows)-1))
    return figure(p,area,**node,base=base)


def figure(p,box,image,*,title=None,finding=None,note=None,highlight=(),frame=None,base='.'):
    '''Place a full image or panel, with optional heading, finding and explanation.'''
    from math import ceil
    x,y,w,h=box
    if highlight and not note:
        raise ValueError('强调文字须在说明中')
    framed=bool(title and note) if frame is None else frame
    outline=p.frame(x,y,w,h) if framed else None
    if title:
        whole._single(title,w-12,20,True)
        p.tag('section','dark_label',title,x,y,w,42)
        y+=49
        h-=49
    if note:
        lines=sum(max(1,ceil(parts._text_span(t,18)/(w-22))) for t in note.splitlines())
        h-=lines*32+14
        desc=p.text('body',note,x+6,y+h+3,w-12,center=True,highlight=highlight)
        if framed:p.bottom(outline,desc)
    if finding:
        whole._single(finding,w-8,20,True)
        h-=35
        p.text('group',finding,x+2,y+h+2,w-4,center=True)
    if h<=10 or w<=22:raise ValueError('图幅不足，重新分配空间')
    a,b,c=art(Path(base),str(image) if isinstance(image,Path) else image)
    return p.picture(a,x+5,y,w-10,h,original=b,panel=c)
