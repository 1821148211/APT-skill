"""Map paper evidence to inspectable files and reusable, source-bound panels."""
from pathlib import Path
import json, re
import pymupdf
from research_layout import panel_crop
from file_records import digest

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
                if lines[j]!=model:raise ValueError(f'核对 {obj} 的系列顺序')
                row=list(map(float,lines[j+1:j+1+len(metrics)]))
                if len(row)!=len(metrics):raise ValueError('缺读数')
                values.append(row)
                j+=1+len(metrics)
            if j<len(lines) and re.fullmatch(r'[-+]?\d*\.\d+',lines[j]):raise ValueError('有剩余数据，核对指标')
            result.append((obj,*zip(*values)))
        return result

    def index(self):
        from locate import scan_paper,prose_candidates
        records=list(scan_paper(self.pdf))
        cues=list(prose_candidates(self.pdf))
        from content_probe import mine,prompts
        passages=mine(self.doc)
        overview=['先回查改变主张的原句，以下只是候选。',*prompts(passages),'逐页材料']
        for n,page in enumerate(self.doc,1):
            name=f'p{n:02}'
            (self.folder/(name+'.txt')).write_text(self.text(n),'utf8')
            page.get_pixmap(matrix=pymupdf.Matrix(1.5,1.5)).save(self.folder/(name+'.png'))
            tiles=[]
            for i,im in enumerate(page.get_image_info(),1):
                rect=pymupdf.Rect(im['bbox'])*page.rotation_matrix
                if rect.width<30 or rect.height<30:continue
                tiles.append(f'{i}({round(rect.x0)},{round(rect.y0)} {round(rect.width)}×{round(rect.height)})')
            local=[r for r in records if r['page']==n]
            text=' '.join(r['label']+'→'+str(r['route'] or 'panel') for r in local)
            action=[]
            for token,target in [(r'encoder|input|output|branch|路径|输入|分支','network'),(r'loss|penalty|constraint|损失|约束','flow'),(r'baseline|误差|基线','compare'),(r'whereas|however|受限|相比','rows')]:
                if re.search(token,self.text(n),re.I):action.append(target)
            overview.append(f'{name} {text}  图块 {" ".join(tiles)}  候选 {" ".join(action)}')
        (self.folder/'evidence.json').write_text(json.dumps(dict(pdf=str(self.pdf),sha256=digest(self.pdf),figures=records,prose=cues,passages=passages),ensure_ascii=False,indent=2),'utf8')
        (self.folder/'index.txt').write_text('\n'.join(overview),'utf8')
        print('\n'.join(overview))
        print('逐页图文、图注/正文候选已保存。图块序号按页面，不等于图号。passages.context 提供相邻语句，原页优先。核实原页后用 Paper.panel / split / pairs。')

if __name__=='__main__':
    import argparse
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('pdf',type=Path,help='论文 PDF')
    parser.add_argument('folder',type=Path,help='取材输出目录')
    args=parser.parse_args()
    Paper(args.pdf,args.folder).index()
