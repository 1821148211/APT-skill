"""Native tables and charts. All geometry is in points."""
from math import isfinite,ceil
from evidence_parts import _text_span,interval_plot,bars
from pptx.dml.color import RGBColor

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
  p.tag('section','dark_label',v,t0+(3 if j else 0),y,w-(3 if j else 0)-(3 if j<len(widths)-1 else 0))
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
  p.tag('section','dark_label',title,x+sum(widths[:i])+left,y,w-left-(4 if j+1<len(bands) else 0))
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
def _xy_value(value):
 # XlsxWriter serializes floating-point cells at 16 significant digits.
 return float(format(value,'.16G')) if type(value) is float else value

def _tick_range(lo,hi,step):
 # Compare decimal bounds directly. 12 nominal intervals can divide to 12.000000000000002.
 from decimal import Decimal
 width=Decimal(str(hi))-Decimal(str(lo))
 unit=Decimal(str(step))
 return 0<unit<=width<=12*unit

def _point_indices(series,marks):
 # A single x must identify one observation. Repeated x requires the measured pair.
 if not isinstance(marks,dict) or not marks.keys()<=series.keys():
  raise ValueError('marks 需要已存在的系列名及其横坐标列表')
 result={}
 for name,targets in marks.items():
  wanted=set(targets)
  hits={}
  for i,(x,y) in enumerate(series[name]):
   if y is None:continue
   for key in (x,(x,y)):
    if key not in wanted:continue
    if key in hits:raise ValueError(f'{name} 的 {key} 不唯一，请指定唯一的 (x,y)')
    hits[key]=i
  if wanted-hits.keys():raise ValueError(f'{name} 无对应实测点：{wanted-hits.keys()}')
  result[name]=sorted(set(hits.values()))
 return result

def scatter(p,box,series,specs,*,marks=None,font='Microsoft YaHei',exception='图表使用统一中西文字体',palette=None,_lines=False):
 """marks={'系列名':[x, ...]} 突出原生数据点。横坐标重复时传 (x,y)，不插值。"""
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
  if not title.strip() or not all(isfinite(v) for v in (lo,hi,step)) or not _tick_range(lo,hi,step):raise ValueError('坐标标题需含单位，检查范围和刻度密度')
  digits=max(0,*[-Decimal(str(v)).normalize().as_tuple().exponent for v in (lo,step)])
  if digits>5:raise ValueError('刻度精度不足，请换单位')
  formats.append('0.'+'0'*digits if digits else '0')
 if sum(_text_span(k,14,False)+30 for k in series)>w-30:raise ValueError('图例过密，拆组或改精确表')
 data=XyChartData();cache=[]
 for k,points in series.items():
  if not k.strip() or k.startswith('=') or not points:raise ValueError('核实非空系列和标签')
  line=data.add_series(k)
  columns=[[],[]]
  originals=[{},{}]
  for x,y in points:
   for v,(_,lo,hi,_) in zip((x,y),specs):
    if _lines and v is None and y is None:continue
    if type(v) not in (int,float) or not isfinite(v) or not lo<=v<=hi:raise ValueError('需要成对有限观测，缺测单列，轴不可截断')
   pair=(_xy_value(x),_xy_value(y))
   for j,value in enumerate(pair):
    if value is None:continue
    raw=(x,y)[j]
    if not isfinite(value) or originals[j].setdefault(value,raw)!=raw:
     raise ValueError('工作簿精度不足以区分观测值，请换单位或使用相对坐标')
    columns[j].append(value)
   line.add_data_point(*pair)
  cache.extend(columns)
 marked=_point_indices(series,marks) if marks else {}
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
 for name,ser,color,marker in zip(series,chart.series,palette,[XL_MARKER_STYLE.CIRCLE,XL_MARKER_STYLE.TRIANGLE,XL_MARKER_STYLE.DIAMOND,XL_MARKER_STYLE.SQUARE,XL_MARKER_STYLE.PLUS,XL_MARKER_STYLE.X]):
  ser.format.line.fill.background()
  m=ser.marker;m.style=marker;m.size=6
  m.format.fill.solid();m.format.fill.fore_color.rgb=rgb(color)
  thin=marker in (XL_MARKER_STYLE.PLUS,XL_MARKER_STYLE.X)
  m.format.line.color.rgb=rgb(color if thin else 'FFFFFF');m.format.line.width=Pt(1.6 if thin else .35)
  for index in marked.get(name,()):
   pin=ser.points[index].marker
   pin.style=marker
   pin.size=12
   pin.format.fill.solid()
   pin.format.fill.fore_color.rgb=rgb(color)
   pin.format.line.color.rgb=rgb(p.colors['red'])
   pin.format.line.width=Pt(2)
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
