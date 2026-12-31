"""Check embedded Excel ranges against displayed chart caches, including custom errors."""
from zipfile import ZipFile
from pathlib import Path
from io import BytesIO
import math,re,posixpath,sys
from lxml import etree as ET
from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries
def window(rows,lo,hi):
 """A measured subset. Preserve gaps and irregular spacing for XY charts."""
 if not lo<hi or not rows:raise ValueError('空范围')
 prev=None;out=[]
 for x,y in rows:
  if not math.isfinite(x) or (prev is not None and x<=prev) or (y is not None and not math.isfinite(y)):raise ValueError('时间顺序或读数异常')
  if lo<=x<=hi:out.append((x,y))
  prev=x
 if sum(y is not None for x,y in out)<1:raise ValueError('没有实测点')
 return out
def rate(value,base,*,unit,ref_unit,scope,ref_scope):
 if not scope or scope!=ref_scope or not unit or unit!=ref_unit or not all(math.isfinite(z) for z in (value,base)) or base<=0:raise ValueError('分母、单位或统计对象不匹配')
 return 100*(1-value/base)
def _derived_values(root,ns):
 """Only check the named arithmetic comparison created by difference_plot."""
 from decimal import Decimal
 def items(node,tag,kind):
  return {int(pt.get('idx')):pt.findtext('c:v',namespaces=ns)
          for pt in node.findall('c:'+tag+'/c:'+kind+'Ref/c:'+kind+'Cache/c:pt',ns)}
 for ser in root.findall('.//c:barChart/c:ser',ns):
  title=items(ser,'tx','str').get(0) or ''
  # Preserve arithmetic checks for charts saved by earlier versions.
  separator=next((s for s in ('  − 各组读数（','  减去各参照（') if s in title),None)
  if not separator:continue
  target,unit=title.rsplit(separator,1)
  suffix='%' if target.endswith('%') and unit=='百分点）' else ' '+unit[:-1]
  def value(label):
   if not label.endswith(suffix):raise ValueError('差值图的题签与参照单位不一致')
   v=label[:-len(suffix)].rsplit('  ',1)[-1].replace('−','-')
   if not re.fullmatch(r'[+\-]?\d+(?:\.\d+)?',v):raise ValueError('差值图须保留原始读数')
   return Decimal(v)
  cats=items(ser,'cat','str');vals=items(ser,'val','num')
  if not cats or cats.keys()!=vals.keys():raise ValueError('差值与参照缺失或错位')
  for i,label in cats.items():
   if value(target)-value(label)!=Decimal(vals[i]):
    raise ValueError('差值与原值不符，按同一来源重建图题、参照标签和系列：'+label)

def audit(path):
 counts=[];ns={'c':'http://schemas.openxmlformats.org/drawingml/2006/chart'}
 with ZipFile(path) as z:
  for f in z.namelist():
   if not re.fullmatch(r'ppt/charts/chart\d+.xml',f):continue
   root=ET.fromstring(z.read(f));refs=root.findall('.//c:numRef',ns)
   if root.xpath('.//c:plotArea/*[c:dLbls/c:showVal[@val="1" or @val="true" or not(@val)]]'
                 '/c:ser/c:dLbls/c:showVal[@val="0" or @val="false"]',namespaces=ns):
    print('复看数值标签',f,'图表启用数值，部分系列关闭。请对照实图确认是否有意。',file=sys.stderr)
   rel='ppt/charts/_rels/'+posixpath.basename(f)+'.rels'
   if rel not in z.namelist():counts.append((f,'无嵌入工作簿，回查原图'));continue
   books=[k.get('Target') for k in ET.fromstring(z.read(rel)) if k.get('Target','').endswith('.xlsx')]
   if len(books)!=1:counts.append((f,'非单一嵌入工作簿，人工核实'));continue
   name=posixpath.normpath(posixpath.join('ppt/charts',books[0])).lstrip('/')
   wb=load_workbook(BytesIO(z.read(name)),data_only=True)
   total=0
   for ref in refs+root.findall('.//c:strRef',ns):
    formula=ref.findtext('c:f',namespaces=ns) or ''
    if not re.fullmatch(r".+!\$?[A-Z]+\$?[0-9]+(:\$?[A-Z]+\$?[0-9]+)?",formula):
     raise ValueError(f'{f} 需人工核对引用 {formula}')
    sheet,rng=formula.rsplit('!',1);ws=wb[(sheet[1:-1].replace("''","'") if sheet.startswith("'") and sheet.endswith("'") else sheet)]
    a,b,c,d=range_boundaries(rng)
    if (c-a+1)*(d-b+1)>100000:raise ValueError('引用范围过大，需单独审阅')
    values=[v for row in ws.iter_rows(min_row=b,max_row=d,min_col=a,max_col=c,values_only=True) for v in row]
    pts={int(pt.get('idx')):pt.findtext('c:v',namespaces=ns) for pt in ref.findall('.//c:pt',ns)}
    count=ref.find('.//c:ptCount',ns)
    if count is None or int(count.get('val'))!=len(values) or len(pts)!=len(ref.findall('.//c:pt',ns)):
     raise ValueError(f'{f} {formula} 缓存长度或重复索引异常')
    if any(i<0 or i>=len(values) for i in pts):raise ValueError(f'{f} 缓存索引超范围')
    for i,v in enumerate(values):
     pv=pts.get(i)
     if v is None and pv in (None,''):continue
     if v is None or pv is None or not (math.isclose(float(v),float(pv),rel_tol=1e-12,abs_tol=1e-13) if ref in refs else str(v)==pv):raise ValueError(f'{f} {formula}[{i}] 工作簿 {v} 缓存 {pv}')
     total+=1
   _derived_values(root,ns)
   counts.append((f,total if total else '无可核实引用'))
 return counts
if __name__=='__main__':
 import argparse
 parser=argparse.ArgumentParser(description=__doc__)
 parser.add_argument('files',nargs='+',type=Path,help='待核对图表的 PPTX 文件')
 for f in parser.parse_args().files:print(f,audit(f))
