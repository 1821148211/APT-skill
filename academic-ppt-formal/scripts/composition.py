"""Evidence routing and native compositions. All geometry is in points."""
from math import isfinite,ceil
import re
from evidence_parts import _text_span,interval_plot,bars,figure_space
from pptx.dml.color import RGBColor

# name, relation, figure count, preferred width/height, native implementation, fallback
LIB={
 'figpair':('并列原图',2,1.3,'panel_row 或 paired_columns','分开展示并保留同一尺度'),
 'scatter':('成对观测',1,1.5,'scatter','原图或同一口径精确读数'),
 'ranges':('比较区间与零线',2,1.4,'twin_ranges','端点与参照同行'),
 'metrics':('多指标权衡',3,1.1,'metric_panels','同序读数'),
 'bound':('按实有对象绑定',0,0,'保留已指定的记录与部件','原件回查'),
 'mixed':('多类证据',0,0,'同一问题下按原图和指标配对','主图和复核分开'),
 'delta':('固定目标与多项参照',1,2.4,'visual_data.difference_plot','逐项核对原值'),
 'bars':('同口径比较',1,2.1,'visual_data.compare_points','直接对读'),
 'numeric':('实测数据',1,1.8,'比较用 compare_points，连续变化用 trend，配对观测用 scatter','同序读数'),
 'trend':('连续变化',1,2.2,'visual_data.trend','原曲线'),
 'interval':('带区间的估计',1,1.8,'interval_plot','同行区间'),
 'matrix':('问题与验证',0,0,'matrix','同行对照'),
 'pairs':('同尺度对照',2,1.85,'twins','同序读数表'),
 'bounds':('区间判别',1,1.8,'bounds','精确区间表'),
 'groups':('分组读数',0,0,'groups','同口径分表'),
 'detail':('整体与局部',2,1.4,'locator + paired_columns','整图与局部分页'),
 'branch':('分支与汇聚',0,0,'mechanism_pair','分支逐行写依据'),
 'sequence':('有序步骤',0,0,'process + flow_link','分步与对应产物'),
 'row':('同一对象多项读数',0,0,'p.table','按对象拆分'),
 'hero':('单图定位',1,1.6,'figure_readings','原图独页'),
 'peers':('同级图证',3,1.15,'evidence_columns','同尺度分两页'),
 'screen':('条件筛选',0,0,'threshold_plot','阈值、原值、判定同排'),
 'portions':('组成与分母',0,0,'partition','分母跟随各组'),
 'free':('自行组织',0,0,'p.text / p.picture','保留用户原页')}
def route(e,previous=None):
 """Prefer explicit evidence and comparisons. Free text only breaks ties."""
 text=' '.join(str(e.get(k,'')) for k in ('ask','point','keep','read','structure'))
 purpose=' '.join(str(e.get(k,'')) for k in ('ask','point','read'))
 has=lambda q:re.search(q,purpose,re.I)
 needs=e.get('need') or []
 visual=e.get('visual') or {}
 pictures=max(len(e.get('figures') or []),needs.count('picture'),visual.get('picture',0) or 0)
 points=e.get('points') or []
 table=bool(e.get('cells') or 'table' in needs or visual.get('table'))
 chart=bool('chart' in needs or visual.get('chart') or points)
 # Respect an explicitly chosen representation. Multiple evidence roles are not interchangeable.
 if pictures:
  if has('局部放大|主图与局部|全程与局部|全貌与局部'):return 'detail'
  if table or chart:return 'mixed'
  return {1:'hero',2:'figpair',3:'peers'}.get(pictures,'free')
 if e.get('records') or e.get('units') or visual.get('connector') or visual.get('flow_arrow'):
  return 'bound'
 interval=bool(e.get('bounds') or has('区间|上下界|跨零|置信|误差棒'))
 if table:
  if interval and chart:return 'bounds'
  if chart:return 'mixed'
  if interval and e.get('cells'):return 'groups'
  if has('问题.{0,4}列|问题.{0,6}方法|逐列.{0,6}验证|问题矩阵'):return 'matrix'
  if has('分组表头|分组读数|分母') or (has('均值|平均|总体|组间|种间') and has('最大|最差|极值|峰值|组内|种内|层内')):return 'groups'
  return 'row'
 if chart:
  # An interval along the time axis is not a confidence interval.
  if not e.get('bounds') and not has('置信|预测区间|区间估计|误差棒|上界|下界|跨零'):
   interval=bool(re.search('区间',re.sub('时间区间|观测区间|采样区间|时间轴区间|横轴区间','',purpose)))
  if interval:
   if has('两组|两种|两个基准|两套|两项对照') and not points:return 'ranges'
   return 'interval'
  if points and all(len(q)==3 and '减去各参照（' in str(q[0]) for q in points):return 'delta'
  if e.get('chart_side') in ('left','right'):return 'pairs'
  if has('局部放大|主图与局部|全程与局部|总览与细节'):return 'detail'
  if has('条形图|柱状图|柱图|系数排名|各组相关系数|比较相关系数|各组均值|分组柱'):return 'bars'
  if has('散点|点云|点群|中心化.{0,8}点|配对观测|线性关联|个体.{0,8}相关'):return 'scatter'
  if not has('仅有两端|只有首末|只比起止|只比首尾|仅比较两期|只画起止') and has('时间轴|时间曲线|年际变化|月度走势|每年都|每月都|年均.{0,12}月均|月均.{0,12}年均|按时点|两条线|两线同|两线共|两条折线|两条序列|折线|逐年|逐月|轨迹|曲线'):return 'trend'
  if has('重画.{0,20}点|成对.{0,8}观测|逐点'):return 'scatter'
  if has('时间序列|时序|随.{1,12}变化|按月|历年|趋势|非等距') and not has('仅有两端|只有首末|只比起止|只比首尾|仅比较两期|只画起止'):return 'trend'
  if has('[XY]轴'):return 'scatter'
  if not points and has('均值|平均') and has('最差|极值|最大值|峰值'):return 'metrics'
  if not points and has('Pearson|正相关|负相关|相关系数|相关从|偏差.{0,12}相关'):return 'scatter'
  if points or has('分类对比|单批|各组|类别|对照组'):return 'bars'
  return 'numeric'
 if has('分支|汇聚|两条路径|中介'):return 'branch'
 if has('交接|处理步骤|工序|流程|传递|沿.{0,6}路径|从.{0,12}到.{0,10}步骤'):return 'sequence'
 if has('阈值|达标|门槛'):return 'screen'
 if has('占比|分母|构成'):return 'portions'
 if has('技术路线|实验设计|如何对应|问题.{0,8}验证|按列.{0,8}对照'):return 'matrix'
 return 'free'

def plan(items):
 """One short instruction per evidence item. Never change a table binding behind the author's back."""
 last=None
 for n,e in enumerate(items,1):
  question=' '.join(str(e.get(k,'')) for k in ('ask','point','read'))
  key=route(e,last)
  name,count,ratio,call,alt=LIB[key]
  seq=[]
  if key=='delta':seq.append('用与提纲完全相同的目标和参照，保留参加相减的原始读数。')
  if e.get('cells') and re.search('反而|领先|比.{1,16}[高低]|相差|变化|升高|下降|更低|更高|跨零|趋势|变差|最差|差异|反转|提高|降低|多大|多少',question) and not re.search('逐格|查表|逐行核算|保留原表',question):
   from visual_data import points_from_cells
   try:
    pts=points_from_cells(e['cells'],percent=str(e['cells'][0][2]).strip().endswith(('%','％')))
    if len(pts)>=2:
     cols={t[0] for t in pts}
     units={u for k in cols for u in re.findall('[（(]([^()（）]+)[）)]',k)}
     if len(units)>1:seq.append('列的单位不同。若要比较方向，按单位拆出图组。')
     else:seq.append('先试图示。同口径、同单位且类别完整时，用 points_from_cells 取点，compare_points 作图。')
   except ValueError:seq.append('若主要看差异，先从原表选可比子集作图，保持反例和分母。')
  if key==last and key not in ('free','bound'):seq.append('同一比较沿用位置、单位和色义；若问题改变，复查是否仍适合上一页的读法。')
  figures=[f.get('pixels') for f in e.get('figures',[]) if isinstance(f,dict) and f.get('pixels')]
  if figures and all(isinstance(v,(list,tuple)) and len(v)==2 and all(isinstance(x,(float,int)) and x>0 for x in v) for v in figures):
   seq.append('原图宽高比 '+', '.join(f'{a/b:.2f}' for a,b in figures)+'。')
   if key=='figpair' and max(a/b for a,b in figures)<.95:seq.append('两幅窄图按同一缩放率并排，说明放侧面。')
  if key=='metrics':seq.append('分别写明每组分母，同名指标同尺。')
  if key=='trend':seq.append('先从原件取完整序列。points 可能只列核验点，不能用两点补画轨迹。先查横轴间距与断测。跨页复用同一曲线时保持颜色。')
  if key=='scatter':seq.append('每点来自同一对有效观测。只有相关系数时比较系数，不虚构坐标。')
  if key=='ranges':seq.append('两个基准、每组两个同序指标才用此组合。')
  if key=='bars' and e.get('points'):seq.append('核实 points 是全量数据还是少数核验点。')
  yield f'{n:02} {name}  {call}。'+''.join(seq)
  last=key


def fit(key,*,images=(),labels=(),box=(34,165,892,330),glyphs=(),locked=False):
 x,y,w,h=box
 if min(w,h)<=0 or min(x,y)<0:raise ValueError('核实版心')
 if locked:return '保留原位','只改授权对象'
 if key not in LIB or key=='free':return '自由构图','无匹配'
 name,count,ratio,call,alt=LIB[key]
 if len(images)!=count:return '自由构图',alt
 if count and h<=104:return '自由构图',alt
 if glyphs and len(glyphs)!=count:raise ValueError('每图提供关键字像素高')
 col=(w-18*(count-1))/max(1,count)
 for i,(a,b) in enumerate(images):
  if min(a,b)<=0:raise ValueError('核实原图尺寸')
  scale=min(col/a,(h-104)/b)
  if glyphs and glyphs[i]*scale<12:return '自由构图',alt
  if abs(a/b/ratio-1)>.55:return '局部换组',alt
 if any(_text_span(str(t),20,True)>col-16 for t in labels):return '局部换组',alt
 return '直接填写',call
def _size(rows,widths,height,header=True):
 if not rows or any(len(r)!=len(widths) for r in rows) or min(widths)<45:raise ValueError('行列不完整或列过窄')
 for i,row in enumerate(rows):
  pt=20 if header and not i else 18
  for j,t in enumerate(row):
   if not str(t).strip() or t is None:raise ValueError('缺测请显式说明')
   if ceil(_text_span(str(t),pt,pt==20)/max(1,widths[j]-8))*pt*1.25+2>height/len(rows):
    raise ValueError(f'第{i+1}行第{j+1}列过密，请换组或拆页')
def matrix(p,rows,widths,*,x=34,y=219,height=271):
 """First row is the separate native column headings, first column is the reading axis."""
 if len(rows)<3 or not 3<=len(widths)<=5 or len(set(rows[0]))!=len(widths):raise ValueError('需要不同题签与至少两层对应关系')
 _size(rows[1:],widths,height-42,False)
 if any(_text_span(v,20,True)>w-16 for v,w in zip(rows[0],widths)):raise ValueError('题签过长，改作同行表')
 t0=x
 for j,(v,w) in enumerate(zip(rows[0],widths)):
  p.text('dark_label',v,t0+(3 if j else 0),y,w-(3 if j else 0)-(3 if j<len(widths)-1 else 0))
  t0+=w
 t=p.table(rows[1:],x,y+42,widths,height-42,header=False)
 for row in t.table.rows:
  for run in row.cells[0].text_frame.paragraphs[0].runs:
   run.font.bold=True;run.font.color.rgb=RGBColor.from_string(p.colors['blue'])
 return t
def groups(p,rows,widths,bands,*,x=34,y=168,height=206,emphasize=()):
 """Each band is (title, consecutive columns including stub if applicable)."""
 _size(rows,widths,height-42)
 if sum(k for _,k in bands)!=len(widths) or any(k<1 for _,k in bands):raise ValueError('题签未覆盖正确列')
 i=0
 for j,(title,k) in enumerate(bands):
  w=sum(widths[i:i+k]);left=4 if j else 0
  if _text_span(title,20,True)>w-24:raise ValueError('分组名过长')
  p.text('dark_label',title,x+sum(widths[:i])+left,y,w-left-(4 if j+1<len(bands) else 0))
  i+=k
 return p.table(rows,x,y+42,widths,height-42,emphasize=emphasize)
def twins(p,titles,categories,series,values,axis,notes,*,marks=None,colors=None,font=None,exception=None,fmt='0.00'):
 """values[panel][series][category]. One scale and series order for both plots."""
 lo,hi,step=axis
 if not lo<=0<=hi or step<=0 or not 1<=(hi-lo)/step<=9:raise ValueError('核实含零共同量程及刻度密度')
 if len(set(titles))!=2 or len(titles)!=2 or len(values)!=2 or len(notes)!=2:raise ValueError('需要两种条件')
 if len(series)>4 or len(set(series))!=len(series) or not series or not categories or len(set(categories))!=len(categories):raise ValueError('请合并图例或拆组')
 if sum(_text_span(s,14,False)+28 for s in series)>390 or len(categories)*len(series)>12:raise ValueError('图例或标签过密，切换读数表')
 if any(len(v)!=len(series) or any(len(r)!=len(categories) or any(type(a) not in (int,float) or not isfinite(a) or not lo<=a<=hi for a in r) for r in v) for v in values):raise ValueError('数据越界、缺测或类别不全')
 out=[]
 for i,x in enumerate((34,489)):
  f,h=p.panel(titles[i],x,163,437,337)
  g=bars(p,(x+10,214,417,225),categories,list(zip(series,values[i])),lower=lo,upper=hi,step=step,fmt=fmt,colors=colors,font=font,exception=exception)
  t=p.text('body',notes[i],x+9,451,419,center=True,highlight=[marks[i]] if marks else [])
  p.bottom(f,t);out.extend([g,t])
 return out
def bounds(p,rows,axis,notes,*,title,interval,unit='%',digits=2,font=None,exception=None):
 """Four (condition,metric,estimate,low,high) rows. Table and graph share values."""
 if len(rows)!=4 or len(notes)!=2 or not 0<=digits<=8:raise ValueError('改用同行区间表')
 data=[];table=[['对照','指标','降幅' if '降幅' in title else '估计',interval]];red=[]
 def val(v):
  t=f'{v:.{digits}f}'
  if float(t)==0 and v!=0:raise ValueError('端点会被舍为零，增加精度')
  return t.replace('-','−')+unit
 for j,(a,m,v,l,h) in enumerate(rows):
  data.append((a+m,v,l,h));table.append([a,m,val(v),val(l)+' 至 '+val(h)])
  if l<0<h:red.append((j+2,4))
 widths=[73,74,104,220];_size(table,widths,206)
 f,_=p.panel(title,34,167,389,330);h,_=p.panel(notes[0][0],439,167,487,330)
 g=interval_plot(p,(40,215,377,209),data,metric=title,interval=interval,lower=axis[0],upper=axis[1],step=axis[2],reference=0,fmt=('0.'+'0'*digits if digits else '0'),font=font,exception=exception)
 t=p.table(table,447,218,widths,206,emphasize=red)
 b=p.text('body',notes[0][1],40,448,377,center=True)
 r=p.text('body',notes[1],443,448,479,center=True)
 p.bottom(f,b);p.bottom(h,r)
 return t,b,g,r
def compose_auto(p,e,**payload):
 from visual_data import trend,compare_points,difference_plot
 key=route(e)
 if key=='delta':return difference_plot(p,**payload)
 if key=='trend':return trend(p,**payload)
 if key=='bars':return compare_points(p,**payload)
 fn={'metrics':metric_panels,'ranges':twin_ranges,'scatter':scatter,'matrix':matrix,'groups':groups,'pairs':twins,'bounds':bounds}.get(key)
 if fn is None:raise ValueError('改用原生工具 '+LIB[key][3])
 return fn(p,**payload)

def scatter(p,box,series,specs,*,font='Microsoft YaHei',exception='图表使用统一中西文字体',palette=None,_lines=False):
 # Numeric XY only. Do not invent coordinates for missing pairs.
 from pptx.chart.data import XyChartData
 from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_MARKER_STYLE, XL_TICK_LABEL_POSITION, XL_TICK_MARK
 from pptx.util import Pt
 from pptx.oxml.xmlchemy import OxmlElement
 from decimal import Decimal
 rgb=RGBColor.from_string
 left,top,w,h=box
 if left+w>p.content_limits[0]+.05 or top+h>p.content_limits[1]+.05:raise ValueError('图超出版心')
 if min(left,top)<0 or min(w,h)<190 or len(specs)!=2 or not 1<=len(series)<=(4 if _lines else 6):raise ValueError('核实图幅、双轴和系列数')
 palette=palette or ['245E96','D78121','168573','764991','B8354D','525A64']
 if len(palette)<len(series) or len({a.upper() for a in palette[:len(series)]})<len(series):raise ValueError('图例需可区分')
 formats=[]
 for j,(title,lo,hi,step) in enumerate(specs):
  if not title.strip() or not all(isfinite(v) for v in (lo,hi,step)) or not (step>0 and 1<=(hi-lo)/step<=12):raise ValueError('坐标标题需含单位，检查范围和刻度密度')
  digits=max(0,*[-Decimal(str(v)).normalize().as_tuple().exponent for v in (lo,step)])
  if digits>5:raise ValueError('刻度精度不足，请换单位')
  formats.append('0.'+'0'*digits if digits else '0')
 if sum(_text_span(k,14,False)+30 for k in series)>w-30:raise ValueError('图例过密，拆组或改精确表')
 data=XyChartData();cache=[]
 for k,points in series.items():
  if not k.strip() or k.startswith('=') or not points:raise ValueError('核实非空系列和标签')
  line=data.add_series(k)
  for x,y in points:
   for v,(_,lo,hi,_) in zip((x,y),specs):
    if _lines and v is None and y is None:continue
    if type(v) not in (int,float) or not isfinite(v) or not lo<=v<=hi:raise ValueError('需要成对有限观测，缺测单列，轴不可截断')
   line.add_data_point(x,y)
  cache.extend([[x for x in v if x is not None] for v in zip(*points)])
 shp=p.slide.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER_LINES if _lines else XL_CHART_TYPE.XY_SCATTER,*map(Pt,box),data)
 chart=shp.chart
 chart.has_title=False
 chart.has_legend=True
 chart.legend.position=XL_LEGEND_POSITION.TOP
 chart.legend.include_in_layout=False
 def style(f):
  f.name=font;f.size=Pt(14);f.color.rgb=rgb('202A35')
 style(chart.font);style(chart.legend.font)
 for j,(ax,(title,lo,hi,step)) in enumerate(zip([chart.category_axis,chart.value_axis],specs)):
  ax.minimum_scale=lo;ax.maximum_scale=hi;ax.major_unit=step
  ax.major_tick_mark=ax.minor_tick_mark=XL_TICK_MARK.NONE
  ax.tick_label_position=XL_TICK_LABEL_POSITION.LOW
  ax.tick_labels.number_format=formats[j]
  ax.has_major_gridlines=bool(j)
  if j:
   ax.major_gridlines.format.line.color.rgb=rgb('DCE4EC')
   ax.major_gridlines.format.line.width=Pt(.6)
  ax.format.line.color.rgb=rgb('7992A5')
  ax.has_title=True
  t=ax.axis_title.text_frame
  t.text=title
  style(t.paragraphs[0].runs[0].font)
  if j:t._txBody.bodyPr.set('rot','-5400000')
  style(ax.tick_labels.font)
 for ser,color,marker in zip(chart.series,palette,[XL_MARKER_STYLE.CIRCLE,XL_MARKER_STYLE.TRIANGLE,XL_MARKER_STYLE.DIAMOND,XL_MARKER_STYLE.SQUARE,XL_MARKER_STYLE.PLUS,XL_MARKER_STYLE.X]):
  ser.format.line.fill.background()
  m=ser.marker;m.style=marker;m.size=6
  m.format.fill.solid();m.format.fill.fore_color.rgb=rgb(color)
  thin=marker in (XL_MARKER_STYLE.PLUS,XL_MARKER_STYLE.X)
  m.format.line.color.rgb=rgb(color if thin else 'FFFFFF');m.format.line.width=Pt(1.6 if thin else .35)
 for el in chart._chartSpace.xpath('.//c:axId|.//c:crossAx'):el.set('val',str(abs(int(el.get('val')))))
 for prop in chart._chartSpace.xpath('.//a:defRPr|.//a:rPr'):
  prop.set('sz','1400')
  for tag in ('latin','ea','cs'):
   if not prop.xpath('./a:'+tag):
    node=OxmlElement('a:'+tag);node.set('typeface',font);prop.append(node)
   for node in prop.xpath('./a:'+tag):node.set('typeface',font)
 return p.reg(shp,'chart',chart_cache=cache,chart_font=font,exception=exception)

def metric_panels(p,methods,metrics,bands,*,box=(34,163,892,262),font=None,exception=None):
 """metrics = [(metric with unit, [first,second], upper, step, fmt)], bands = [(scope, panel count)]."""
 from pptx.util import Pt
 x,y,w,h=box;n=len(metrics);gap=16;col=(w-gap*(n-1))/n
 if min(x,y)<0 or x+w>p.content_limits[0]+.05 or y+h>p.content_limits[1]+.05:raise ValueError('组合超出版心')
 if n not in (2,3) or len(set(methods))!=2 or len(methods)!=2 or col<250 or h<225:raise ValueError('两种方案和两到三项指标，图宽至少 250 pt')
 if not 1<=len(bands)<=n or sum(k for _,k in bands)!=n or any(type(k)!=int or k<1 for _,k in bands):raise ValueError('每一列归入明确的统计范围')
 for name,values,hi,step,fmt in metrics:
  if len(values)!=2 or not 0<step<=hi or not all(type(v) in (int,float) and isfinite(v) and 0<=v<hi for v in values):raise ValueError('此组合只画非负读数，须为标签留出净距')
  if fmt in ('0','0.0','0.00','0.000') and values[0]!=values[1] and len({round(v,fmt.count('0')-1) for v in values})==1:raise ValueError('舍入后差异不可见，增加标签精度')
  if _text_span(name,18,True)>col-10:raise ValueError('指标名无法在本列完整显示')
 for i,(name,vals,hi,step,fmt) in enumerate(metrics):
  for other,_,oh,os,_ in metrics[:i]:
   if name==other and (hi,step)!=(oh,os):raise ValueError('同一指标不能更换量程')
 out=[];start=0
 for title,count in bands:
  frame,head=p.panel(title,x+start*(col+gap),y,col*count+gap*(count-1),h);out.append(head);start+=count
 for i,(name,vals,hi,step,fmt) in enumerate(metrics):
  xx=x+i*(col+gap)
  out.append(p.text('structural_output',name,xx+5,y+52,col-10,center=True))
  g=bars(p,(xx+6,y+91,col-12,h-99),methods,[(name,vals)],lower=0,upper=hi,step=step,fmt=fmt,point_colors=['86B2D0',p.colors['blue']],font=font,exception=exception)
  g.chart.plots[0].gap_width=90
  g.chart.plots[0].data_labels.font.bold=True
  out.append(g)
 return out

def twin_ranges(p,titles,groups,axis,*,metric,interval,unit='%',digits=2,font=None,exception=None):
 """Compare paired independent baseline definitions. One (label,value,low,high) per observation."""
 from pptx.util import Pt
 if len(groups)!=2 or len(set(titles))!=2 or len(titles)!=2 or not 1<=digits<=5:raise ValueError('两种对照和有效精度')
 if [r[0] for r in groups[0]]!=[r[0] for r in groups[1]] or len(groups[0])!=2:raise ValueError('两图须有两个同序指标')
 lo,hi,step=axis
 def show(v):
  s=f'{v:.{digits}f}'
  if v!=0 and float(s)==0:raise ValueError('下界或上界被舍入为零')
  return s.replace('-','−')+unit
 out=[]
 for i,rows in enumerate(groups):
  x=34+455*i
  pretty=[(f'{k}  {show(v)}\n{show(a)} 至 {show(b)}',v,a,b) for k,v,a,b in rows]
  if any(_text_span(line,14,False)>185 for lab,*_ in pretty for line in lab.splitlines()):raise ValueError('端点太密，改用同行表')
  f,t=p.panel(titles[i],x,164,437,334)
  g=interval_plot(p,(x+8,218,421,267),pretty,metric=metric,interval=interval,lower=lo,upper=hi,step=step,reference=0,fmt='0.'+'0'*digits,font=font,exception=exception)
  g.chart.category_axis.format.line.width=Pt(1.7)
  out.extend([t,g])
 return out
