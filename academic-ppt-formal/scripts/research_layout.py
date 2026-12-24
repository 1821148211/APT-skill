"""Native scientific figure assemblies. Source coordinates always mean left, top, width, height."""
from dataclasses import dataclass
from pathlib import Path
from hashlib import sha256
from io import BytesIO
import sys,math
from PIL import Image
from evidence_parts import grid,locator,figure_title,_fit_line,_text_span
from rich_deck import contain


@dataclass(frozen=True)
class Panel:
    path: Path
    original: Path
    note: str
    pixels: tuple
    bounds: tuple
    digest: str
    source_digest: str
    page: int | None = None

    def put(self,p,box):
        if sha256(self.path.read_bytes()).hexdigest()!=self.digest:
            raise ValueError('局部文件已变，重新从原件提取并回看范围')
        if sha256(self.original.read_bytes()).hexdigest()!=self.source_digest:
            raise ValueError('裁切后来源已改变，重新从原件定位并核对范围')
        pic=p.picture(self.path,*box,original=self.original,panel=self.note)
        p.plan['images'][-1]['crop_source']=dict(page=self.page,bounds=list(self.bounds))
        return pic


def _area(box):
    x,y,w,h=box
    if (not all(type(v) in (int,float) and math.isfinite(v) for v in box)
            or min(x,y)<0 or min(w,h)<=0 or max(x+w,y+h)>1+1e-9):
        raise ValueError('矩形按左、上、宽、高四个比例 0–1 给出，不传右下角坐标')
    return x,y,w,h


def _valid(p,box):
    x,y,w,h=box
    if (not all(math.isfinite(v) for v in box) or min(x,y)<0 or min(w,h)<=0
            or x+w>p.content_limits[0]+.01 or y+h>p.content_limits[1]+.01):
        raise ValueError('超出已扣页脚的版心。请缩短文案或重分区域。')


def _materialize(source,bounds,page):
    x,y,w,h=_area(bounds)
    if page is not None:
        import pymupdf as pdf
        with pdf.open(source) as d:
            if d.needs_pass:raise ValueError('PDF 需先解锁，请使用有权读取的副本。')
            if not d.is_pdf or type(page)!=int or page<1 or page>len(d):
                raise ValueError('PDF 使用从 1 开始的实体页码')
            pg=d[page-1]
            W,H=pg.rect.width,pg.rect.height
            region=pdf.Rect(x*W,y*H,(x+w)*W,(y+h)*H)&pg.rect
            scale=min(6,3800/max(region.width,region.height))
            pix=pg.get_pixmap(matrix=pdf.Matrix(scale,scale),clip=region,alpha=False,colorspace=pdf.csRGB)
            return pix.tobytes('png'),(pix.width,pix.height),tuple(bounds)
    if source.suffix.lower()=='.pdf':
        raise ValueError('PDF 需 page=实体页码。按显示整页的宽高定义裁切比例。')
    with Image.open(source) as src:
        if getattr(src,'n_frames',1)>1 or src.getexif().get(274,1)!=1:
            raise ValueError('请先核对原件的页帧或旋转方向，提供方向确定的单张原图')
        W,H=src.size
        a,b,c,d=round(W*x),round(H*y),round(W*(x+w)),round(H*(y+h))
        if min(c-a,d-b)<2:raise ValueError('局部范围不足两个像素')
        crop=src.crop((a,b,c,d))
        if crop.mode not in ('RGB','RGBA','L','P','LA','1','I;16'):
            raise ValueError('原图色彩模式不适合直接保存为 PNG，先核定转换后的颜色及数值')
        out=BytesIO()
        # Crops are created from pixels, never re-sampled or annotated into the source.
        crop.save(out,format='PNG')
        return out.getvalue(),crop.size,(a/W,b/H,(c-a)/W,(d-b)/H)


def panel_crop(source,bounds,scope,*,page=None,folder='panels'):
    """按原图比例裁一块，返回 Panel，使用 pic=panel.put(p,(x,y,w,h))。
    例 a=panel_crop('full.png',(0,0,.50,1),'左图，含轴与单位')。PDF 再传 page=3，
    此时比例相对旋转后整页，按页面渲染叠加图例和矢量字为像素。
    用 panel_proof(a) 查看裁区外缘，打开 a.path 核真实端点。核对图不可入稿。
    bind_figures 使用 a.path 而非整图。顺序为左、上、宽、高，均为 0–1。
    """
    src=Path(source).resolve()
    if not isinstance(scope,str) or not scope.strip():raise ValueError('写明原图位置和保留范围')
    data,pixels,area=_materialize(src,bounds,page)
    if min(pixels)<2:raise ValueError('裁切范围过小')
    digest=sha256(data).hexdigest()
    out=Path(folder).resolve()
    out.mkdir(parents=True,exist_ok=True)
    path=out/(digest[:24]+'.png')
    try:
        with path.open('xb') as f:f.write(data)
    except FileExistsError:
        if path.is_symlink() or path.read_bytes()!=data:raise ValueError('裁图缓存不符，使用新目录')
    origin=f'PDF 第 {page} 页' if page else '原图'
    note=f'{scope.strip()}（{origin}左上宽高比例 '+', '.join(f'{v:.6g}' for v in area)+'）'
    return Panel(path,src,note,pixels,area,digest,sha256(src.read_bytes()).hexdigest(),page)


def _context(source,bounds,page):
    """Retain a rim beyond the selection. Marks never go on the picture used in the deck."""
    from PIL import ImageDraw,ImageOps
    x,y,w,h=_area(bounds)
    a=max(0,x-w*.12)
    b=max(0,y-h*.16)
    c=min(1,x+w*1.12)
    d=min(1,y+h*1.16)
    raw,_,region=_materialize(source,(a,b,c-a,d-b),page)
    with Image.open(BytesIO(raw)) as im:
        im.thumbnail((1650,1150),Image.Resampling.LANCZOS)
        view=im.convert('RGB')
    u,v,dx,dy=region
    x0,x1=(round(view.width*(z-u)/dx)+12 for z in (x,x+w))
    y0,y1=(round(view.height*(z-v)/dy)+12 for z in (y,y+h))
    out=ImageOps.expand(view,border=12,fill='#edf2f6')
    draw=ImageDraw.Draw(out)
    for i,col in [(5,'white'),(4,'#a60056'),(3,'#a60056'),(2,'white')]:
        draw.rectangle((x0-i,y0-i,x1+i,y1+i),outline=col)
    return out


def panel_proof(panel,*,folder=None):
    """给 panel_crop 的结果另存带邻区的边界核对图，返回路径。只供取区检查。
    看紫红框外有没有漏掉坐标，框内有没有混入相邻分图、脚注或栏线。边缘为近似定位。
    用 panel.path 查看实际入稿图。例 print(panel_proof(a))。
    """
    if (not isinstance(panel,Panel) or sha256(panel.original.read_bytes()).hexdigest()!=panel.source_digest
            or sha256(panel.path.read_bytes()).hexdigest()!=panel.digest):
        raise ValueError('使用来源及图像均未改动的 panel_crop 结果')
    im=_context(panel.original,panel.bounds,panel.page)
    buf=BytesIO()
    im.save(buf,format='PNG')
    data=buf.getvalue()
    base=Path(folder) if folder is not None else panel.path.parent/'review'
    base.mkdir(parents=True,exist_ok=True)
    dst=base/('context-'+sha256(data).hexdigest()[:24]+'.png')
    try:
        with dst.open('xb') as f:f.write(data)
    except FileExistsError:
        if dst.is_symlink() or dst.read_bytes()!=data:raise ValueError('边界核对图已改变，使用新的输出目录。')
    return dst


def _unpack(art):
    if isinstance(art,Panel):return art.path,art.pixels
    path=Path(art)
    with Image.open(path) as im:return path,im.size


def _insert(p,art,box):
    if isinstance(art,Panel):return art.put(p,box)
    return p.picture(art,*box,original=art)


def _column_centers(pic,marks):
    if (not 2<=len(marks)<=5 or any(type(v) not in (float,int) or
            not math.isfinite(v) or not 0<v<1 for v in marks)
            or any(a>=b for a,b in zip(marks,marks[1:]))):
        raise ValueError('按图中从左至右的实际次序给出 2–5 个中心位置，取图宽的 0–1 比例。')
    if (not hasattr(pic,'image') or not min(pic.width,pic.height)>0 or pic.rotation
        or any((pic.crop_left,pic.crop_right,pic.crop_top,pic.crop_bottom))
        or pic._element.xpath('./p:spPr/a:xfrm[@flipH="1" or @flipV="1" or @flipH="true" or @flipV="true"]')):
        raise ValueError('请用已按实际所需范围取出的原图，不能再翻转、旋转或二次裁切。')
    return [pic.left.pt+u*pic.width.pt for u in marks]


def column_readings(p,box,picture,centers,rows,*,emphasize=()):
    """将图中近等距的 2–5 个对象和下方原生表的读数列垂直对齐。返回表对象。
    picture 是已插入本页的图对象。centers 为各对象中心占实图宽度的比例，按从左至右给出。
    rows 含表头和行名，第一列放量名或条件。例：
    t=column_readings(p,(34,362,892,128),pic,[.25,.75],[['对象','甲','乙'],['直径（mm）','4','6']])
    图在表的右侧两列上方时可这样排。核对每列读数与原图对象。位置不匀时改用标签对读。
    """
    _valid(p,box)
    x,y,w,h=box
    if picture._element.getparent() is not p.slide.shapes._spTree:
        raise ValueError('图和读数表须在同一页')
    positions=_column_centers(picture,centers)
    n=len(positions)
    if y<(picture.top+picture.height)/12700+3 or len(rows)<2 or any(
            len(r)!=n+1 for r in rows) or len(set(map(str,rows[0][1:])))!=n:
        raise ValueError('表放在图下。首列为行名，表头按原图顺序逐列注明不同对象。')
    # The right edge is fixed. Fit a single pitch to all declared centres.
    steps=[n-j-.5 for j in range(n)]
    pitch=sum((x+w-u)*k for u,k in zip(positions,steps))/sum(k*k for k in steps)
    stub=w-n*pitch
    if (min(pitch,stub)<56 or h/len(rows)<32 or
        any(abs(x+w-k*pitch-u)>pitch*.05 for k,u in zip(steps,positions))):
        raise ValueError('实际图位无法同表格等宽列对齐。把表右边移到末项外约半个间隔，给左侧行名留宽。间距不均改用 p.table 按名称对应。')
    widths=[stub]+[pitch]*n
    for i,row in enumerate(rows):
        for j,value in enumerate(row):
            _fit_line(str(value),widths[j]-7,18 if i else 20,not i or (i+1,j+1) in emphasize)
    t=p.table(rows,x,y,widths,h,emphasize=emphasize)
    p.plan.setdefault('picture_columns',[]).append(dict(picture=picture.shape_id,table=t.shape_id,
        centers=list(centers),headers=list(map(str,rows[0][1:]))))
    return t


def panel_issues(slide,spec,n):
    """Use the same picture checks before saving and after actual reflow."""
    for key,kind,check in (('picture_columns','picture_column_mismatch',verify_columns),
                           ('zoom_pairs','zoom_pair_mismatch',verify_zoom)):
        if spec.get(key):
            for message in check(slide,spec):
                yield dict(slide=n,kind=kind,fix=message)


def verify_columns(slide,spec):
    """Recheck geometry and order in a saved deck, independent of cell evidence."""
    shapes={a.shape_id:a for a in slide.shapes}
    for pair in spec.get('picture_columns',[]):
        try:
            pic,t=shapes[pair['picture']],shapes[pair['table']]
            centers=_column_centers(pic,pair['centers'])
            cols=list(t.table.columns)
            headers=[c.text for c in t.table.rows[0].cells][1:]
            if (len(cols)!=len(centers)+1 or headers!=pair['headers'] or
                    any(c.is_merge_origin or c.is_spanned for c in t.table.iter_cells())):
                raise ValueError('读数列或对象顺序发生变化')
            left=t.left.pt+cols[0].width.pt
            if (t.rotation or t.top<pic.top+pic.height or
                    abs(sum(c.width.pt for c in cols)-t.width.pt)>.3):
                raise ValueError('需将读数表置于图下并保持原宽')
            for label,ref,col in zip(headers,centers,cols[1:]):
                if not col.width or abs(left+col.width.pt*.5-ref)>col.width.pt*.05+.1:
                    raise ValueError(f'请将“{label}”列中心对准图中对应对象')
                left+=col.width.pt
        except (ArithmeticError,AttributeError,KeyError,IndexError,ValueError,TypeError,OSError) as exc:
            yield str(exc)


def panel_row(p,box,items,*,gap=18,glyph_px=None,align='height'):
    """同一比较的 2–4 张原图同高对读，每图下方带居中原生图题。返回扁平对象列表。
    items=[('条件甲',panel_a),('条件乙',panel_b)]，图为 Panel 或完整文件路径。
    可传 glyph_px=[18,19] 估落版关键字高。align='scale' 只用于同一像素比例的原始分图。
    """
    _valid(p,box)
    x,y,w,h=box
    n=len(items)
    if (not 2<=n<=4 or gap<8 or h<110 or w<150*n
            or align not in ('height','scale') or (glyph_px is not None and len(glyph_px)!=n)):
        raise ValueError('保留 2–4 幅可辨认的同级图、各自的短图题及图间净距')
    titles=[s.strip() for s,_ in items]
    if len(set(titles))!=n:raise ValueError('各图题注明不同条件，公共量名只写一次')
    dims=[_unpack(im)[1] for _,im in items]
    weights=[a/b if align=='height' else a for a,b in dims]
    room=w-gap*(n-1)
    if room<=0:raise ValueError('栏缝超出图片区域')
    widths=[u*room/sum(weights) for u in weights]
    for name,z in zip(titles,widths):_fit_line(name,z-15,20,True)
    f=min(min(ww/a,(h-39)/b) for ww,(a,b) in zip(widths,dims))
    H=min(h-39,min(ww*b/a for ww,(a,b) in zip(widths,dims))) if align=='height' else max(b*f for a,b in dims)
    if H<60:raise ValueError('图面不足。改用两排或选关键分图。')
    cell=grid(box,columns=weights,rows=[1],gap_x=gap)
    out=[]
    for i,((name,art),(a,b)) in enumerate(zip(items,dims)):
        l,_,z,_=cell(0,i)
        dh=H if align=='height' else b*f
        dw=a*dh/b
        top=y+(h-39-H)*.5+H-dh
        pic=_insert(p,art,(l+(z-dw)/2,top,dw,dh))
        label=figure_title(p,name,[pic],top+dh+5,width=z)
        out.extend((pic,label))
        if glyph_px is not None:
            value=glyph_px[i]
            if not isinstance(value,(float,int)) or not 0<value<=b:
                raise ValueError('关键字高用原图内实际墨迹像素，不用字号')
            ink=value*pic.height.pt/b
            if ink<10:print(f'{name} 的必要字形只有约 {ink:.1f} pt 高，放大或另标轴名、图例和关键值。',file=sys.stderr)
    return out


def zoom_pair(p,box,overview,area,titles,*,folder='panels',share=.47,gap=24):
    """同一来源的全图与局部。左图原位可编辑空框，右图按同一坐标无损截取，两幅图题分别置于图下。
    overview 为图文件或 Panel，area 为相对左图的 (左,上,宽,高) 比例，titles=(总图题,局部题)。
    例 zoom_pair(p,(34,142,892,275),image,(.2,.2,.3,.4),('全貌','框内细节'))。
    核对局部实际标尺、轴和图例。完整图未含文字时不能用框臆测数值。
    """
    _valid(p,box)
    if (not .24<=share<=.76 or gap<12 or len(titles)!=2 or titles[0]==titles[1]
            or box[2]<420 or box[3]<140):
        raise ValueError('总图和局部分别给出图题，核对净距和宽度')
    path,dims=_unpack(overview)
    detail=panel_crop(path,area,titles[1],folder=folder)
    x,y,w,h=box
    W=(w-gap)*share
    boxes=[(x,y,W,h-40),(x+W+gap,y,w-gap-W,h-40)]
    for title,r in zip(titles,boxes):_fit_line(title,r[2]-15,20,True)
    whole=contain(path,*boxes[0]);part=contain(detail.path,*boxes[1])
    factor=(part[2]/detail.pixels[0])/(whole[2]/dims[0])
    if factor<1.05:raise ValueError('实际展示未放大。缩小选区或增大局部栏。')
    if min(whole[2]*detail.bounds[2],whole[3]*detail.bounds[3])<9:
        raise ValueError('定位框过小，先选取包含相邻参照的较完整分图。')
    pic=_insert(p,overview,boxes[0])
    mark=locator(p,pic,detail.bounds,titles[1],color=p.colors['red'])
    inset=detail.put(p,boxes[1])
    out=[pic,mark,inset]
    for caption,picture,b in zip(titles,(pic,inset),boxes):
        out.append(figure_title(p,caption,[picture],y+h-35,width=b[2]))
    # Keep the crop-to-marker link in the local plan, never in the notes.
    p.plan.setdefault('zoom_pairs',[]).append(dict(overview=pic.shape_id,detail=inset.shape_id,
        mark=mark.shape_id,bounds=list(detail.bounds),dimensions=list(dims)))
    return out


def verify_zoom(slide,spec):
    """Recompute crop pixels and the marker position from the final editable deck."""
    shapes={s.shape_id:s for s in slide.shapes}
    for pair in spec.get('zoom_pairs',[]):
        try:
            origin,detail,mark=(shapes[pair[k]] for k in ('overview','detail','mark'))
            if len({origin.shape_id,detail.shape_id,mark.shape_id})!=3:
                raise ValueError('图与定位框身份重复')
            u,v,w,h=_area(pair['bounds'])
            with Image.open(BytesIO(origin.image.blob)) as im,Image.open(BytesIO(detail.image.blob)) as zoom:
                a,b=im.size
                if [a,b]!=pair['dimensions']:raise ValueError('原图大小改变')
                sample=im.crop((round(a*u),round(b*v),round(a*(u+w)),round(b*(v+h))))
                if sample.size!=zoom.size or sample.convert('RGBA').tobytes()!=zoom.convert('RGBA').tobytes():
                    raise ValueError('局部并非框内原始像素')
                if detail.width/zoom.width < origin.width/a*1.04:raise ValueError('失去放大效果')
                for pic,size in ((origin,im.size),(detail,zoom.size)):
                    if (pic.rotation or pic.width<=0 or pic.height<=0
                            or abs((pic.width/pic.height)/(size[0]/size[1])-1)>.003
                            or any((pic.crop_left,pic.crop_right,pic.crop_top,pic.crop_bottom))
                            or pic._element.xpath('./p:spPr/a:xfrm[@flipH="1" or @flipV="1" or @flipH="true" or @flipV="true"]')):
                        raise ValueError('图片拉伸、翻转、旋转或再裁切')
            from hierarchy import picture_outline
            from strict_delivery import box_pt
            if not picture_outline(mark._element,box_pt(mark._element),[box_pt(origin._element)]):
                raise ValueError('原图标记不可见或范围越界')
            target=[origin.left+u*origin.width,origin.top+v*origin.height,w*origin.width,h*origin.height]
            if any(abs(a-b)>12700*.3 for a,b in zip(target,(mark.left,mark.top,mark.width,mark.height))):
                raise ValueError('框选范围已偏离实际放大区域')
        except (ArithmeticError,AttributeError,KeyError,IndexError,ValueError,TypeError,OSError) as exc:
            yield str(exc)


def linked_panels(p,box,common,items,*,gap=20,common_height=None):
    """上方一张共用示意或装置图，下方两组各带局部、读数和解释。只适合宽的共用图和窄的两幅分图。
    common 用文件或 Panel，items 每项为 (组题,局部图,关键读数,单行解释)。
    返回 (共用图,两组对象)。无真实共享图不要补图。
    量名、图例和时点须由原图或共享条件写清。若首要任务是读密集轴，改用 panel_row 或 zoom_pair。
    """
    _valid(p,box)
    if len(items)!=2 or gap<12 or items[0][0]==items[1][0]:
        raise ValueError('需要两组不同的题图、读数和解释，中央要有净距')
    x,y,w,h=box
    col=(w-gap)/2
    _,(a,b)=_unpack(common)
    # The overview must visibly span the reading axes of both groups.
    span=col+gap
    top=common_height if common_height is not None else min(h-218,max(span*b/a+2,h*.34))
    if type(top) not in (int,float) or not math.isfinite(top):
        raise ValueError('共图高度用正的有限数值')
    if top<75 or min(w,top*a/b)<span or h-top-8<202:
        raise ValueError('上图按原比例不能覆盖下方两组的中心并留下可读分图。换宽图或拆开讲，勿拉伸。')
    bh=h-top-8
    layouts=[]
    for title,art,value,note in items:
        _fit_line(title,col-14,20,True)
        _,(iw,ih)=_unpack(art)
        remaining=max(_text_span(value,20,True),_text_span(note,18,False))+20
        ww=min(col-remaining-27,col*.46)
        if ww<90 or min(bh-63,ww*ih/iw)<105:
            raise ValueError('组内图过小。只保留一项直接支持读数的局部，保留标尺。需完整读图时改分栏或拆页。')
        layouts.append(ww)
    iw=min(layouts)
    for title,art,value,note in items:
        _,(a,b)=_unpack(art)
        if min(bh-63,iw*b/a)<105:raise ValueError('两图宽高比差异大，改为独立布置')
        _fit_line(value,col-iw-42,20,True)
        _fit_line(note,col-iw-42,18)
    whole=_insert(p,common,(x,y,w,top))
    result=[]
    for i,(title,art,value,note) in enumerate(items):
        left=x+i*(col+gap)
        y0=y+top+8
        f,t=p.panel(title,left,y0,col,bh)
        image=_insert(p,art,(left+10,y0+51,iw,bh-63))
        mid=y0+42+(bh-42)*.5
        read=p.text('local_result',value,left+iw+18,mid-45,col-iw-26,center=True)
        body=p.text('body',note,left+iw+18,mid+2,col-iw-26,center=True)
        p.bottom(f,body)
        result.append((image,read,body))
    return whole,result


def equation_reading(p,box,expression,terms,check,*,label_width=150):
    """讲清一个短公式、2–4 个符号及一次代入或极限检验。返回可编辑文本，不是公式编辑器对象。
    terms=[('符号','测量含义（单位）'),...]。复杂分式和矩阵保留论文图。
    """
    _valid(p,box)
    x,y,w,h=box
    if not 2<=len(terms)<=4 or len({a for a,b in terms})!=len(terms):
        raise ValueError('用 2–4 个不同的符号或物理量说明，勿堆满定义')
    step=(h-108)/len(terms)
    if step<49 or not 65<=label_width<w-130:raise ValueError('预留每项一行及代入检查的空间')
    _fit_line(expression,w-16,24,True)
    _fit_line(check,w-16,18,True)
    for term,meaning in terms:
        _fit_line(term,label_width-15,20,True)
        _fit_line(meaning,w-label_width-24,18)
    result=[p.text('main_column_heading',expression,x,y,w,center=False)]
    for i,(term,meaning) in enumerate(terms):
        t=y+50+step*i+(step-43)/2
        result.append(p.text('local_result',term,x,t+5,label_width,center=False))
        result.append(p.text('body',meaning,x+label_width+8,t,w-label_width-8))
    result.append(p.text('structural_output',check,x,y+h-36,w,center=True))
    return result

def focus_stack(p,box,overview,items,*,folder='panels',minimum=1.3):
    """一张总图对应 2–3 个不同局部。items 每项是 ((左,上,宽,高),短题,读法)，坐标为总图比例。
    先确定区域和读法。程序搜索栏宽，按纵向位置排序，编号在图外，避免压图。局部需真正放大。
    若需贴图连线、横向并列或重叠选区，请另选构图。"""
    from evidence_parts import numbered
    _valid(p,box)
    items=list(items)
    if len(items) not in (2,3) or not 1.05<=minimum<=10:raise ValueError('需两三个独立局部和有效放大要求')
    x,y,w,h=box
    path,dims=_unpack(overview)
    parts=[]
    for bounds,title,body in items:
        if not title.strip() or not body.strip():raise ValueError('每个局部需有独立发现')
        detail=panel_crop(path,bounds,title,folder=folder)
        u,v,r,t=detail.bounds
        parts.append((v+t/2,detail,title,body))
    parts.sort(key=lambda i:i[0])
    if len(set(a[2] for a in parts))!=len(parts):raise ValueError('请分别指出各局部的差异')
    pitch=h/len(parts)
    choices=[]
    for share in range(32,55,2):
        W=w*share/100
        whole=contain(path,x,y,W,h)
        a,b,c,d=whole
        if c<W-20:continue
        for ratio in range(27,54,3):
            tile=(w-W-80)*ratio/100
            tx=x+W+80+tile
            width=x+w-tx
            rows=[]
            last=-100
            for i,(mid,z,title,body) in enumerate(parts):
                top=y+i*pitch
                u,v,r,t=z.bounds
                cy=b+d*mid
                if cy-last<44 or not y+19<=cy<=y+h-19 or min(c*r,d*t)<12:break
                if i and v<parts[i-1][1].bounds[1]+parts[i-1][1].bounds[3]+3/d:break
                last=cy
                loc=(x+W+59,top+8,tile,pitch-16)
                l,m,j,k=contain(z.path,*loc)
                scale=j/z.pixels[0]*dims[0]/c
                if scale<minimum or min(j,k)<56 or width<135 or _text_span(title,20,True)>width-61:break
                lines=sum(max(1,math.ceil(_text_span(t,18)/(width-16))) for t in body.splitlines())
                height=50+33*lines
                if height>pitch-5:break
                rows.append((loc,cy,tx,top+(pitch-height)/2,width,scale,j*k))
            if len(rows)==len(parts):
                score=min(c*d/(w*h*.36),1)+min(q[-1] for q in rows)/(pitch*pitch)+width/w*.25
                choices.append((score,whole,rows))
    if not choices:raise ValueError('总览或局部不可读。先核选区是否纵向分离，再压缩说明、聚焦单处或改用同尺度并排。')
    _,whole,rows=max(choices,key=lambda a:a[0])
    pic=_insert(p,overview,whole)
    for i,((mid,z,title,body),(loc,cy,tx,ty,width,scale,_)) in enumerate(zip(parts,rows),1):
        mark=locator(p,pic,z.bounds,title,color=p.colors['red'])
        badge=p.text('dark_label',str(i),whole[0]+whole[2]+10,cy-19,38,38,oval=True)
        detail=z.put(p,loc)
        head=numbered(p,i,title,tx,ty+3,width)
        key=p.slide.shapes[-2]
        desc=p.text('body',body,tx,ty+47,width)
        p.plan.setdefault('zoom_pairs',[]).append(dict(overview=pic.shape_id,detail=detail.shape_id,
            mark=mark.shape_id,bounds=list(z.bounds),dimensions=list(dims)))
        p.plan.setdefault('focus_rows',[]).append([mark.shape_id,badge.shape_id,detail.shape_id,key.shape_id,
            head.shape_id,desc.shape_id,y+(i-1)*pitch,y+i*pitch,minimum,i])
    return pic
