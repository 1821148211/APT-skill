"""Measure figure edges, alignment, guide separation and table widths."""
import re

def _table_check(shape):
    tab=shape.table
    cols=list(tab.columns)
    if not 3<=len(cols)<=7 or len(tab.rows)<3:return
    widths=[c.width.pt for c in cols]
    if widths[0]*1.55>=min(widths[1:]):return
    rows=list(tab.rows)
    if any(c.is_spanned or c.is_merge_origin for c in tab.iter_cells()):return
    from evidence_parts import _text_span
    def need(j):
        return max(_text_span(t,20 if i==0 else 18,True)
                   for i,row in enumerate(rows)
                   for t in (row.cells[j].text.splitlines() or ['']))
    if need(0)<.64*widths[0] or max(need(j)/widths[j] for j in range(1,len(cols)))>.54:return
    return f'首列仅 {widths[0]:.0f} pt，后列至少 {min(widths[1:]):.0f} pt。指标挤而数值稀，按真实字宽和共同列宽重新分配，可用 studio.table_widths。'

def walkthrough(slide,plan=None,task='',*,previous=''):
    """Use measured picture and table geometry for review."""
    shapes=list(slide.shapes)
    named=[(a.name,a) for a in shapes]
    pics=[a for name,a in named if int(a.shape_type)==13 and None not in (a.top,a.width,a.height)
          and a.top.pt>=60 and a.width.pt*a.height.pt>8500]
    def item(kind,message,objs):
        return dict(kind=kind,message=message,ids=[a.shape_id for a in objs])
    yield from figure_guides(shapes)
    if pics:
        near={}
        for pic in pics:
            # Inspect what was actually embedded, including crops supplied as image paths.
            from research_layout import image_edges
            sides=image_edges(pic)
            if sides:near[pic.shape_id]='、'.join(sides)
        if near:
            edges='，'.join(f'图 {n} 的{v}边' for n,v in near.items())
            yield item('picture_edge',edges+'有笔画贴边。对原件看刻度、图例和曲线是否被切断，完整边框可保留。',[p for p in pics if p.shape_id in near])
        alignment=uneven_row(pics)
        if alignment:yield alignment
    for _,a in named:
        if a.has_table:
            warning=_table_check(a)
            if warning:yield item('column_balance',warning,[a])

def figure_guides(shapes):
    """Read editable controls. Never infer vector directions or move data anchors."""
    groups={}
    for a in shapes:
        m=re.fullmatch(r'axis_guide_([xy])_(\d+)_\d+',a.name)
        if m:
            axis,picture=m.groups()
            groups.setdefault((axis,picture),[]).append((a.left.pt if axis=='x' else a.top.pt,a.shape_id))
    for (axis,picture),marks in groups.items():
        ordered=sorted(marks)
        for (u,left),(v,right) in zip(ordered,ordered[1:]):
            if v-u<12:
                yield dict(kind='close_guides',ids=[left,right],message=f'同一图上两条定位线相距 {v-u:.1f} pt。投影时难以区分就按真实坐标放大这一段，保留刻度和邻近参照。不要为了加宽间距移动落点。')
                break

def uneven_row(pics):
    """Only side-by-side, centre-aligned, equal-width peers. Keep intentional hierarchies."""
    for first in pics:
        row=sorted((a for a in pics if abs(a.width.pt-first.width.pt)<=3 and
                    abs((a.top.pt+a.height.pt/2)-(first.top.pt+first.height.pt/2))<=4),key=lambda a:a.left)
        if len(row)<3 or any(a.left+a.width>b.left for a,b in zip(row,row[1:])):continue
        heights=[a.height.pt for a in row]
        if max(heights)-min(heights)>max(8,.08*max(heights)):
            return dict(kind='uneven_row',ids=[a.shape_id for a in row],
                        message='同排图宽相等，高度为 '+ '、'.join(f'{h:.0f}' for h in heights)+' pt。检查上下边沿。相同任务优先用 studio.aligned_panels 等高按比例展示，题签同步对齐。保留真实尺度差异，不能拉伸或切掉参照。')
