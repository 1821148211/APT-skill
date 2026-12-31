"""Map paper evidence to inspectable files and reusable, source-bound panels."""
from pathlib import Path
import json, re
import pymupdf
from research_layout import panel_crop
from file_records import digest, load
from hashlib import sha256
from math import isfinite

# Read only indexed files beside this outline. Never open a path supplied by PDF text.
def observations(outline,*,paper=None):
    """Resolve author's independent observations. Range checks do not certify meaning."""
    path=Path(outline)
    lines=path.read_text('utf-8-sig').splitlines() if path.is_file() else []
    return _observations(path,lines,paper)

def _rows(lines):
    return [s.strip()[2:].strip() for s in lines if s.strip().startswith('@ ')]

def _observations(outline,lines,paper):
    rows=_rows(lines)
    if not rows and not paper:return []
    base=outline.resolve().parent/'material'
    index=base/'evidence.json'
    if 'observations.md' in rows:
        if rows!=['observations.md'] or outline.name=='observations.md':
            raise ValueError('独立观察和内嵌观察只选一种，避免同一编号指向两处。')
        notes=outline.with_name('observations.md')
        if not notes.is_file():raise ValueError('提纲指定的 observations.md 不在同目录')
        rows=_rows(notes.read_text('utf-8-sig').splitlines())
        if not rows:raise ValueError('observations.md 中没有 @ 页:行 | 观察')
    if not index.is_file():
        if rows:raise ValueError('找不到提纲同目录 material/evidence.json。请核对取材目录。')
        return []
    info=load(index)
    cache=info.get('text_index') or {}
    if isinstance(paper,dict) and isinstance(paper.get('image'),(str,Path)):
        img=Path(paper['image'])
        if img.name=='p01.png' and digest(img)!=cache.get('opening'):
            raise ValueError('导读首页与提纲取材不同，请核对论文。')
    if not rows:return []
    facts=[]
    pages={}  # Bytes checked and used within this read only.
    pictures=set()
    for i,row in enumerate(rows,1):
        scope,sep,what=row.partition('|')
        match=re.fullmatch(r'(\d+):(?:(\d+)(?:-(\d+))?|((?:图|表|附|Fig|Tab|页|面板).+))',scope.strip())
        if not match or not sep or not what.strip():
            raise ValueError(f'第 {i} 项观察用 @ 页号:行号范围或图号 | 观察')
        p,start,end,visual=match.groups()
        p=int(p)
        if not 1<=p<=len(cache['pages']):raise ValueError(f'第 {i} 项观察的 PDF 页码越界')
        path=base/f'p{p:02}.txt'
        if p not in pages:
            data=path.read_bytes()
            if sha256(data).hexdigest()!=cache['pages'][p-1]:
                raise ValueError(f'取材文本第 {p} 页已改变，请回查原件')
            pages[p]=data.decode('utf8').splitlines()
        if visual:
            pic=path.with_suffix('.png')
            if p not in pictures:
                if not pic.is_file() or (cache.get('images') and digest(pic)!=cache['images'][p-1]):
                    raise ValueError(f'图片第 {p} 页已改变或缺失')
                pictures.add(p)
            excerpt=f'{pic.name} {visual}（看原图）'
        else:
            lines=pages[p]
            start,end=int(start),int(end or start)
            if not 1<=start<=end<=len(lines):raise ValueError(f'第 {i} 项页内行号越界 {scope}')
            excerpt=' '.join(s.strip() for s in lines[start-1:end]).strip()
            if not excerpt:raise ValueError(f'第 {i} 项范围为空，图表用 页:图号')
        facts.append(dict(id=i,loc=scope.strip(),observation=what.strip(),excerpt=excerpt,pdf=info['sha256']))
    return facts

def cited_topic(text,facts):
    """Optional references to observations. Existing non-paper outlines stay unchanged."""
    if not facts:return text,[]
    found=re.match(r'^\[([\d,， ]+)\]\s*(.+)',text)
    if not found:return text,[]
    keys=[int(i) for i in re.split('[，, ]+',found[1].strip()) if i]
    if not keys or not all(1<=i<=len(facts) for i in keys):raise ValueError('观察编号不存在 '+text)
    return found[2].strip(),[facts[i-1] for i in dict.fromkeys(keys)]

class Paper:
    def __init__(self, pdf, folder):
        self.pdf=Path(pdf).resolve()
        self.folder=Path(folder).resolve()
        self.folder.mkdir(parents=True, exist_ok=True)
        self.doc=pymupdf.open(self.pdf)

    def text(self,n):
        return self.doc[n-1].get_text()

    def panel(self,n,scope,region=(0,0,1,1),*,image=None):
        """Page-relative or relative to the displayed image, numbered from 1."""
        if not 1<=n<=len(self.doc): raise IndexError(n)
        page=self.doc[n-1]
        if image is not None:
            if image<1: raise ValueError('图块序号从 1 开始')
            rect=pymupdf.Rect(page.get_image_info()[image-1]['bbox'])*page.rotation_matrix
            W,H=page.rect.width,page.rect.height
            l,t,w,h=region
            if min(l,t)<0 or min(w,h)<=0 or l+w>1.000001 or t+h>1.000001:raise ValueError(scope)
            region=((rect.x0+l*rect.width)/W,(rect.y0+t*rect.height)/H,w*rect.width/W,h*rect.height/H)
        return panel_crop(self.pdf,region,scope,page=n,folder=self.folder/'parts')

    def split(self,n,image,names,*,cols=1,xs=None,ys=None):
        """Uniform grid or supplied interior cuts. Inspect all extracted panels."""
        if not names or len(names)%cols or len(set(names))!=len(names):raise ValueError('按行给所有子图唯一名称')
        def edges(v,k):
            a=[0]+(list(v) if v is not None else [j/k for j in range(1,k)])+[1]
            if len(a)!=k+1 or sorted(set(a))!=a:raise ValueError('分隔位置与子图数不符')
            return a
        X,Y=edges(xs,cols),edges(ys,len(names)//cols)
        result={}
        for i,label in enumerate(names):
            r,c=divmod(i,cols)
            result[label]=self.panel(n,label,(X[c],Y[r],X[c+1]-X[c],Y[r+1]-Y[r]),image=image)
        return result

    def pairs(self,n,objects,models,metrics):
        """Read stacked two-model numeric blocks. Reject partial or ambiguous matches."""
        lines=[s.strip() for s in self.text(n).splitlines() if s.strip()]
        if len(models)!=2 or len(set(models))<2 or not objects or not metrics:raise ValueError('需双系列和指标')
        result=[]
        for obj in objects:
            hits=[i for i,v in enumerate(lines) if v==obj and lines[i+1:i+2]==[models[0]]]
            if len(hits)!=1:raise ValueError(f'{obj} 无法唯一定位，查表头与原页后手录')
            j=hits[0]+1
            values=[]
            for model in models:
                if j>=len(lines) or lines[j]!=model:raise ValueError(f'核对 {obj} 的系列顺序')
                row=list(map(float,lines[j+1:j+1+len(metrics)]))
                if len(row)!=len(metrics):raise ValueError('缺读数')
                if not all(map(isfinite,row)):raise ValueError(f'{obj} 的读数不是有限数，请回查原表')
                values.append(row)
                j+=1+len(metrics)
            if j<len(lines) and re.fullmatch(r'[-+]?\d*\.\d+',lines[j]):raise ValueError('有剩余数据，核对指标')
            result.append((obj,*zip(*values)))
        return result

    def index(self):
        from locate import scan_paper
        records=list(scan_paper(self.pdf))
        overview=['逐页材料']
        numbered=[]
        for n,page in enumerate(self.doc,1):
            name=f'p{n:02}'
            raw=self.text(n)
            numbered.extend(f'{n}:{j} {line}' for j,line in enumerate(raw.splitlines(),1))
            (self.folder/(name+'.txt')).write_text(raw,'utf8')
            page.get_pixmap(matrix=pymupdf.Matrix(1.5,1.5)).save(self.folder/(name+'.png'))
            tiles=[]
            for i,im in enumerate(page.get_image_info(),1):
                rect=pymupdf.Rect(im['bbox'])*page.rotation_matrix
                if rect.width<30 or rect.height<30:continue
                tiles.append(f'{i}({round(rect.x0)},{round(rect.y0)} {round(rect.width)}×{round(rect.height)})')
            local=[r for r in records if r['page']==n]
            text=' '.join(r['label'] for r in local)
            overview.append(f'{name} {text}  图块 {" ".join(tiles)}')
        images=[digest(self.folder/f'p{i:02}.png') for i in range(1,len(self.doc)+1)]
        (self.folder/'lines.txt').write_text('\n'.join(numbered),'utf8')
        (self.folder/'evidence.json').write_text(json.dumps(dict(pdf=str(self.pdf),sha256=digest(self.pdf),figures=records,prose=[],passages=[],
            text_index=dict(images=images,opening=images[0],pages=[digest(self.folder/f'p{i:02}.txt') for i in range(1,len(self.doc)+1)]) if len(self.doc) else None),ensure_ascii=False,indent=2),'utf8')
        (self.folder/'index.txt').write_text('\n'.join(overview),'utf8')
        print('\n'.join(overview))
        print('全文行号在 lines.txt。图块号不等于图号，请看原页核对。')

if __name__=='__main__':
    import argparse
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('pdf',type=Path,help='论文 PDF')
    parser.add_argument('folder',type=Path,help='取材输出目录')
    args=parser.parse_args()
    Paper(args.pdf,args.folder).index()
