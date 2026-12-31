"""Native scientific schematics. Coordinates are local, independent of slide position."""
import math
from copy import deepcopy
from pptx.util import Pt
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.oxml.xmlchemy import OxmlElement
from rich_deck import paint
from evidence_parts import _component_rgb, _text_span


class Sketch:
    """共用局部坐标的科学示意。先用 rect、dot、path、arc、line 定义结构，再用 copy 和 change 做对照。
    例 s=Sketch(120,80); s.rect('层',5,45,110,22,'pale_blue'); s.line('输入',60,5,60,44,arrow=True)
    view=s.draw(p,box,'结构示意')。view.point(x,y) 供原生标注定位。用 s.view('名称') 传给组合部件。
    """
    def __init__(self,width,height):
        if min(width,height)<=0 or not all(map(math.isfinite,(width,height))):raise ValueError('画布需正宽高')
        self.w,self.h=width,height
        self.parts={}

    def _put(self,key,kind,points,fill,stroke,weight,dash=False,arrow=False):
        if not key or key in self.parts:raise ValueError('构件须有唯一名称')
        self.parts[key]=dict(kind=kind,points=tuple(points),fill=fill,stroke=stroke,weight=weight,dash=dash,arrow=arrow)
        return self

    def rect(self,key,x,y,w,h,fill='pale_blue',stroke=None,weight=1,*,dash=False):
        if min(w,h)<=0:raise ValueError('矩形宽高须为正')
        return self._put(key,'rect',[(x,y),(x+w,y+h)],fill,stroke,weight,dash)

    def dot(self,key,x,y,r,fill='blue',stroke=None,weight=1):
        if r<=0:raise ValueError('半径须为正')
        return self._put(key,'dot',[(x-r,y-r),(x+r,y+r)],fill,stroke,weight)

    def line(self,key,x,y,u,v,stroke='blue',weight=2,*,dash=False,arrow=False):
        return self._put(key,'line',[(x,y),(u,v)],None,stroke,weight,dash,arrow)

    def path(self,key,points,stroke='blue',weight=2,*,fill=None,dash=False):
        """开放折线或填色闭合多边形。一个路径生成一个可编辑自由形状。"""
        return self._put(key,'path',points,fill,stroke,weight,dash)

    def arc(self,key,cx,cy,r,start,end,stroke='blue',weight=2,*,dash=False):
        """角度按数学方向计，画布 y 向下。弧线用等角采样，非实验数据。"""
        if r<=0 or not 0<abs(end-start)<=360:raise ValueError('请核半径和弧段')
        n=max(8,math.ceil(abs(end-start)/2))
        angles=[math.radians(start+i*(end-start)/n) for i in range(n+1)]
        return self.path(key,[(cx+r*math.cos(t),cy-r*math.sin(t)) for t in angles],stroke,weight,dash=dash)

    def copy(self):
        return deepcopy(self)

    def change(self,key,**fields):
        """只修改指定部件。传 visible=False 隐藏，points 替换局部坐标。"""
        if not set(fields)<=set(self.parts[key])|{'visible'} or 'kind' in fields:raise ValueError('未知属性')
        self.parts[key].update(fields)
        return self

    def view(self,name):
        def place(p,box):return self.draw(p,box,name).group
        place.canvas=(self.w,self.h)
        return place

    def draw(self,p,box,name):
        """所有图元按同一比例投影，图元合成可解组原生组。"""
        x,y,w,h=box
        margin=max((s['weight'] for s in self.parts.values() if s.get('visible',True) and s['stroke']),default=0)/2+.01
        view=View((x+margin,y+margin,w-2*margin,h-2*margin),self.w,self.h)
        todo=[]
        for key,s in self.parts.items():
            if not s.get('visible',True):continue
            pts=s['points']
            if (s['kind']=='line' and (s['fill'] or not s['stroke']) or not s['fill'] and not s['stroke'] or not math.isfinite(s['weight']) or s['weight']<=0
                or len(set(map(tuple,pts)))<(3 if s['kind']=='path' and s['fill'] else 2)
                or s['kind']!='path' and len(pts)!=2
                or any(not (-1e-7<=x<=self.w+1e-7 and -1e-7<=y<=self.h+1e-7) for x,y in pts)):
                raise ValueError(f'{key} 坐标、颜色或线宽无效')
            if s['kind'] in ('rect','dot') and any(b<=a for a,b in zip(*pts)):raise ValueError('边界倒置')
            colors=[_component_rgb(p,s[k],key) if s[k] else None for k in ('fill','stroke')]
            todo.append((key,s,[tuple(round(Pt(u)) for u in view.point(*xy)) for xy in pts],colors))
        if not todo:raise ValueError('空图')
        shapes=p.slide.shapes
        objects=[]
        for key,s,pts,colors in todo:
            (x,y),(u,v)=pts[:2]
            if s['kind']=='line':
                a=shapes.add_connector(MSO_CONNECTOR.STRAIGHT,x,y,u,v)
            elif s['kind']=='path':
                builder=shapes.build_freeform(x,y)
                builder.add_line_segments(pts[1:],close=bool(s['fill']))
                a=builder.convert_to_shape()
            else:
                a=shapes.add_shape(MSO_SHAPE.OVAL if s['kind']=='dot' else MSO_SHAPE.RECTANGLE,x,y,u-x,v-y)
            a.name=str(key)
            if s['kind']=='line':
                from pptx.dml.color import RGBColor
                a.line.color.rgb=RGBColor.from_string(colors[1])
            else:paint(a,*colors)
            if s['stroke']:
                a.line.width=Pt(s['weight'])
                if s['dash']:a.line.dash_style=MSO_LINE_DASH_STYLE.DASH
                if s['arrow']:
                    tip=OxmlElement('a:tailEnd')
                    tip.set('type','triangle')
                    a._element.xpath('./p:spPr/a:ln')[0].append(tip)
            objects.append(a)
        view.group=shapes.add_group_shape(objects)
        # Include outer strokes in both coordinate spaces without rescaling the children.
        xf=view.group._element.grpSpPr.xfrm
        pad=math.ceil(Pt(margin))
        for node in (xf.off,xf.chOff):
            node.x-=pad
            node.y-=pad
        for node in (xf.ext,xf.chExt):
            node.cx+=2*pad
            node.cy+=2*pad
        view.group.name=name
        p.plan.setdefault('drawings',[]).append([view.group.shape_id,name,[a.name for a in objects]])
        return view


class View:
    def __init__(self,box,width,height):
        x,y,w,h=box
        if min(w,h)<=0:raise ValueError('示意区不足')
        self.s=min(w/width,h/height)
        self.x=x+(w-width*self.s)/2
        self.y=y+(h-height*self.s)/2

    def symbol(self,p,x,y,text):
        """以局部坐标居中放置可编辑的单行符号。"""
        if not text.strip() or len(text.splitlines())!=1:raise ValueError('请给单行符号')
        u,v=self.point(x,y)
        w=max(38,math.ceil(_text_span(text,20,True))+21)
        obj=p.text('group',text,u-w/2,v-16,w,center=True)
        p.plan.setdefault('diagram_symbols',[]).append([obj.shape_id,text])
        return obj

    def point(self,x,y):
        return self.x+x*self.s,self.y+y*self.s


def annotated(p,box,drawing,notes,*,name,share=.54,gap=20):
    """用同号关联示意图与解释。notes=[((标号中心x,y),短题,解释),...]。坐标取图中空白处。
    程序映射位置、核对序号，预留组间距离，按说明长度分行；原始图形由 Sketch 指定。"""
    from evidence_parts import grid,numbered
    x,y,w,h=box
    notes=list(notes)
    cell=grid(box,columns=[share,1-share],rows=[1],gap_x=gap)
    a,b,c,d=cell(0,1)
    heights=[]
    if not notes:raise ValueError('至少提供一项解释')
    for (u,v),title,body in notes:
        if (not 0<=u<=drawing.w or not 0<=v<=drawing.h or c<110 or not body.strip()
            or _text_span(title,20,True)>c-59):raise ValueError(f'核实标号和短题 {title}')
        heights.append(48+34*sum(max(1,math.ceil(_text_span(t,18)/(c-59))) for t in body.splitlines()))
    slack=(d-sum(heights))/len(notes)
    if slack<0:raise ValueError('解释超出区域，增加栏宽或精简')
    view=drawing.draw(p,cell(0,0),name)
    for i,((u,v),title,body) in enumerate(notes):
        px,py=view.point(u,v)
        mark=p.tag('index','dark_label',str(i+1),px-18,py-18,36,36,oval=True)
        top=b+slack/2+3
        head=numbered(p,i+1,title,a,top,c)
        badge=p.slide.shapes[-2]
        desc=p.text('body',body,a+44,top+35,c-44)
        g=view.group
        p.plan.setdefault('callout_pairs',[]).append([g.shape_id,mark.shape_id,badge.shape_id,
            (Pt(px)-g.left)/g.width,(Pt(py)-g.top)/g.height,desc.shape_id,b,b+heights[i]+slack])
        b+=heights[i]+slack
    return view


def aligned_traces(xs,series,links):
    """同一横轴上的原理示意，禁止代替实测曲线。xs 是递增的归一化位置；series 每行 (line 或 step,各点高度,颜色)。
    高度 0 在下、1 在上。step 按区间给高度。links 为要对齐的内部节点下标。返回 Sketch 和定位函数。"""
    xs=list(xs)
    series=list(series)
    links=list(links)
    if (len(xs)<3 or xs[0]!=0 or xs[-1]!=1 or any(not a<b for a,b in zip(xs,xs[1:]))
        or len(series) not in (2,3) or any(type(i)!=int or not 0<i<len(xs)-1 for i in links)):
        raise ValueError('核对共同横轴及关联节点')
    if len(set(links))!=len(links) or any(b-a<.045 for a,b in zip(xs,xs[1:])):
        raise ValueError('节点重复或过密，请保留原图并局部展开')
    s=Sketch(320,110*len(series))
    def point(row,i,value):
        return 18+282*xs[i],100+110*row-87*value
    for i in links:
        x=point(0,i,0)[0]
        s.line('对应'+str(i),x,6,x,s.h-10,'8FA7BE',1.4,dash=True)
    for row,(kind,values,color) in enumerate(series):
        if (kind not in ('line','step') or len(values)!=len(xs)-(kind=='step')
            or not all(0<=v<=1 for v in values)):raise ValueError('检查各节点或区间的相对高度')
        y=100+110*row
        s.line('横轴'+str(row),18,y,313,y,'506675',1.4,arrow=True)
        s.line('纵轴'+str(row),18,y,18,y-98,'506675',1.4,arrow=True)
        pts=[]
        for i,value in enumerate(values):
            pts.append(point(row,i,value))
            if kind=='step':pts.append(point(row,i+1,value))
        s.path('关系'+str(row),pts,color,3)
        if kind=='line':
            for i in links:s.dot('节点%d_%d'%(row,i),*point(row,i,values[i]),3.6,color)
    return s,point
