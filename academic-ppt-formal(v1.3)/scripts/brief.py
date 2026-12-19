"""Compile a blue body excerpt or a complete talk from one structured plan."""
import argparse
from functools import lru_cache
from pathlib import Path
from PIL import ImageFont
from rich_deck import Deck
from finish_blue import calibrate, audit, read, compact, focus_matches


@lru_cache(maxsize=4)
def font(cjk, bold):
    name=('msyhbd.ttc' if bold else 'msyh.ttc') if cjk else ('arialbd.ttf' if bold else 'arial.ttf')
    try:
        return ImageFont.truetype(name,100)
    except OSError:
        return None


@lru_cache(maxsize=2048)
def advance(c, bold):
    cjk=ord(c)>255
    face=font(cjk,bold)
    return face.getlength(c)/100 if face else (1 if cjk else .56)


def width_pt(text, size, bold=False):
    return size*sum(advance(c,bold) for c in text)


def column_widths(items):
    natural=[max(width_pt(v,18 if i else 20,True) for i,v in enumerate(col))+18
             for col in zip(*items)]
    # Avoid narrow numeric columns. Estimate conservatively, then check actual WPS output.
    share=(892-sum(natural))/len(natural)
    if share<0:
        return [892*x/sum(natural) for x in natural]
    return [x+share for x in natural]


def require(value, where):
    if not isinstance(value,str) or not value.strip() or any(c in value for c in '\r\n\v'):
        raise ValueError(f'{where} needs a nonempty single paragraph')
    return value


def check_page(data,n,base):
    required={'layout','header','lead','source','purpose','focus','read','items'}
    if not isinstance(data,dict):
        raise ValueError(f'page {n}: expected an object')
    from hierarchy import header_error
    if header_error(data.get('header')):
        raise ValueError(header_error(data.get('header')))
    kind=data.get('layout')
    sizes={'flow':(3,3),'compare':(2,6),'rows':(3,3),'figure':(3,2),'table':None}
    if not isinstance(kind,str) or kind not in sizes:
        raise ValueError(f'page {n}: choose {", ".join(sizes)}')
    extra={'notes','condition','summary'}
    if kind=='figure':
        required.add('image')
    if kind=='table':
        extra.add('emphasize')
    if not required<=data.keys() or data.keys()-required-extra:
        raise ValueError(f'page {n}: missing {sorted(required-data.keys())}, unknown {sorted(data.keys()-required-extra)}')
    for key in data.keys()-{'focus','items','emphasize'}:
        require(data[key],f'page {n} {key}')
    if kind=='figure' and not (base/data['image']).is_file():
        raise ValueError(f"page {n}: image missing at {base/data['image']}")
    if data['purpose'] not in ('context','method','finding','plan'):
        raise ValueError(f'page {n} purpose: context, method, finding or plan')
    items=data['items']
    if not isinstance(items,list) or not items or not isinstance(items[0],list):
        raise ValueError(f'page {n}: items must be a nonempty list of lists')
    if kind=='table':
        count,width=len(items),len(items[0])
        if not (3<=count<=6 and 2<=width<=6):
            raise ValueError(f'page {n}: table needs 3–6 rows including header, 2–6 columns')
        marks=data.get('emphasize',[])
        if not isinstance(marks,list) or any(not isinstance(m,list) or len(m) not in (2,3) or
                any(type(v)!=int for v in m[:2]) or not (2<=m[0]<=count and 1<=m[1]<=width) for m in marks):
            raise ValueError(f'page {n}: emphasize 使用 [行,列] 或 [行,列,"格内原词"]，从 1 起算，不含表头强调')
    else:
        count,width=sizes[kind]
    if len(items)!=count:
        raise ValueError(f'page {n}: {kind} needs {count} items')
    for i,row in enumerate(items,1):
        if not isinstance(row,list) or len(row)!=width:
            raise ValueError(f'page {n}: item {i} needs {width} strings')
        for v in row:
            require(v,f'page {n} item {i}')
    if not isinstance(data['focus'],list) or not data['focus']:
        raise ValueError(f'page {n}: supply critical visible text for focus')
    fields=[compact(v) for row in items for v in row]+[compact(data.get('condition',''))]
    for term in data['focus']:
        require(term,f'page {n} focus')
        if not any(focus_matches(term,[v]) for v in fields):
            raise ValueError(f'page {n}: focus {term!r} absent from items and condition. Check the source and page.')
    # Hints only. Do not shrink type, remove evidence, or prevent a real rendering.
    warnings=[]
    def fit(label,v,size,space,bold=False,lines=1):
        w=width_pt(v,size,bold)
        if w>space*lines or any(k*space<w<k*space+size*3 for k in range(1,lines)):
            warnings.append(f'page {n} {label} ~{w:.0f}pt / {space:.0f}pt x {lines}: {v}')
    for key,size,space in [('lead',24,848),('condition',18,845),('summary',24,892),('source',12,891)]:
        if key in data:
            fit(key,data[key],size,space,key in ('lead','summary'))
    if kind=='table':
        from rich_deck import _cell_marks
        marked=_cell_marks(items,marks)
        widths=column_widths(items)
        for i,row in enumerate(items):
            for j,v in enumerate(row):
                fit(f'cell {i+1},{j+1}',v,18 if i else 20,widths[j]-6,not i or (i+1,j+1) in marked)
    else:
        sizes={'flow':[(20,260,1),(18,201,3),(20,234,1)],
               'compare':[(20,437,1),(18,372,2)]+[(20,189,1),(24,189,1)]*2,
               'rows':[(20,145,1),(18,665,1),(18,665,1)],
               'figure':[(20,367,1),(18,367,1 if 'summary' in data and 'condition' in data else 2)]}
        for i,row in enumerate(items,1):
            for j,(v,(size,space,lines)) in enumerate(zip(row,sizes[kind]),1):
                fit(f'item {i}.{j}',v,size,space,size>=20,lines)
    return warnings


def add_page(deck,data,n,base):
    for warning in check_page(data,n,base):
        print('CHECK FIT',warning)
    kind,purpose,items=data['layout'],data['purpose'],data['items']
    p=deck.body(data['header'],data['lead'],purpose,data['source'],notes=data.get('notes',''),
                focus=data['focus'],read=data['read'],
                structure={'figure':'notes','rows':'rows','table':'focus','compare':'parallel','flow':'flow'}[kind])
    t=p.text
    top=162 if 'condition' in data else 130
    end=445 if 'summary' in data else 500
    height=end-top
    if 'condition' in data:
        t('independent_condition',data['condition'],42.2,115,882)
    evidence=[]
    if kind=='flow':
        # Keep peer rows aligned. Center the longest paragraph in the available band.
        lines=max(1,min(3,max(int(width_pt(row[1],18)/201)+1 for row in items)))
        body_y=top+42+(height-42-63-7-32*lines)/2
        for i,(label,detail,output) in enumerate(items):
            x=34+316*i
            frame=p.frame(x,top,260,height)
            heading=t('dark_label',label,x,top,260)
            b=t('body',detail,x+11,body_y,238,parent=heading)
            p.bottom(frame,b)
            t('pale_long_label',output,x+13,end-63,234)
            evidence.append(b)
            if i<2:
                p.arrow(x+269,top+height/2-17,38,34)
    elif kind=='compare':
        lines=2 if any(width_pt(row[1],18)>372 for row in items) else 1
        body_y=top+42+(height-42-113-7-32*lines)/2
        for i,(title,detail,k1,v1,k2,v2) in enumerate(items):
            x=34+i*455
            frame=p.frame(x,top,437,height)
            heading=t('dark_label',title,x,top,437)
            b=t('body',detail,x+14,body_y,409,parent=heading)
            p.bottom(frame,b)
            evidence.append(b)
            for j,(k,v) in enumerate([(k1,v1),(k2,v2)]):
                u=x+11+211*j
                p.expect(k,(u,end-113,204,45),f'pair {i+1} label {j+1}')
                p.expect(v,(u,end-68,204,68),f'pair {i+1} reading {j+1}',True)
                t('group',k,u,end-113,204,center=True)
                evidence.append(t('result',v,u,end-68,204,center=True))
    elif kind=='rows':
        row_h=height/3
        for i,(key,detail,answer) in enumerate(items):
            y=top+i*row_h
            from evidence_parts import label_row
            label,first=label_row(p,key,detail,34,y+(row_h-80)/2,892,label_width=171,gap=19)
            evidence.extend([first,t('body',answer,224,y+(row_h-80)/2+38,702,parent=label)])
    elif kind=='table':
        widths=column_widths(items)
        h=min(height-18, len(items)*59)
        evidence.append(p.table(items,34,top+(height-h)/2,widths,h,emphasize=data.get('emphasize',())))
    else:
        path=base/data['image']
        p.frame(34,top,445,height)
        evidence.append(p.picture(path,43,top+9,427,height-18,original=path))
        row_h=height/3
        for i,(key,detail) in enumerate(items):
            y=top+i*row_h+(row_h-102)/2
            t('dark_label',str(i+1),498,y-3,38,38,oval=True)
            t('group',key,544,y,382)
            evidence.append(t('body',detail,544,y+33,382))
    if 'summary' in data:
        p.summary(data['summary'])
    if purpose=='finding':
        p.claim(*evidence)


def parse_plan(data,base):
    if isinstance(data,list):
        data={'pages':data}
    if not isinstance(data,dict) or not isinstance(data.get('pages'),list) or not data['pages']:
        raise ValueError('Expected a nonempty page array or {mode,title,pages,...}')
    mode=data.get('mode','sample')
    if mode not in ('sample','paper','research'):
        raise ValueError('mode must be sample, paper or research')
    fields={'mode','pages'}
    kwargs={}
    if mode!='sample':
        require(data.get('title'),'title')
        for k in ('title','presenter','date','affiliation'):
            fields.add(k)
            if k in data:
                kwargs[k]=require(data[k],k)
    if mode=='paper':
        fields.add('paper')
        paper=data.get('paper')
        if not isinstance(paper,dict) or set(paper)!={'title','author','journal','summary','image'}:
            raise ValueError('paper needs title, author, journal, summary, image')
        paper={k:require(v,'paper.'+k) for k,v in paper.items()}
        paper['image']=base/paper['image']
        if not paper['image'].is_file():
            raise ValueError(f"paper.image missing at {paper['image']}")
        kwargs['paper']=paper
    if data.keys()-fields:
        raise ValueError(f'Unexpected fields in {mode}: {sorted(data.keys()-fields)}')
    return mode,kwargs,data['pages']


def main():
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument('plan',type=Path)
    ap.add_argument('out',type=Path,nargs='?')
    ap.add_argument('--sample',type=int,nargs='+',help='1-based body pages, in ascending order')
    ap.add_argument('--story',type=Path,help='所选正文对应的证据提纲 JSON。生成多页正文时必需')
    group=ap.add_mutually_exclusive_group()
    group.add_argument('--wps',action='store_true')
    group.add_argument('--check',action='store_true',help='validate plan and estimate fit without writing files')
    args=ap.parse_args()
    print('结构试排。验收前请按来源提纲检查证据、读图与讲述，必要时用 rich_deck 重排。')
    base=args.plan.parent
    if not args.check and not args.out:
        ap.error('Supply a fresh output directory or use --check')
    try:
        mode,kwargs,pages=parse_plan(read(args.plan),base)
        selected=args.sample or list(range(1,len(pages)+1))
        if args.sample:
            if min(selected)<1 or max(selected)>len(pages) or sorted(set(selected))!=selected:
                ap.error('Use increasing body page numbers from 1 to '+str(len(pages)))
            mode,kwargs='sample',{}
        multiple=len(selected)>1
        if args.story:
            from review_story import require_story
            require_story(read(args.story),multiple=multiple)
        elif multiple:
            message='生成多页正文须用 --story 指定所选正文的证据提纲，含绑定 facts、cells 或 points 的关键追问 ask。'
            if not args.check:
                ap.error(message)
            print('仅查页纲。'+message)
        if args.check:
            errors=[]
            for n in selected:
                try:
                    for warning in check_page(pages[n-1],n,base):
                        print('CHECK FIT',warning)
                except ValueError as e:
                    errors.append(str(e))
            if errors:
                ap.error('\n'.join(errors))
            print('Plan checked. Fit estimates only. No file generated or rendered.')
            return
        deck=Deck(**kwargs)
        for n in selected:
            add_page(deck,pages[n-1],n,base)
        dst=args.out
        try:
            dst.mkdir(parents=True,exist_ok=False)
        except FileExistsError:
            ap.error(f'已有输出 {dst} 已保留，请另选新目录。')
        draft=dst/'draft.pptx'
        deck.save(draft,story=args.story)
        if not args.wps:
            print(f'DRAFT ONLY. Export and review in {mode} mode before delivery.')
            return
        contract=draft.with_suffix('.json')
        final,pdf,geo=calibrate(draft,dst,contract)
        raise SystemExit(audit(final,pdf,mode,dst,contract,draft.with_suffix('.plan.json'),geo,story=args.story))
    except (ValueError,OSError,RuntimeError,ImportError) as e:
        ap.error(str(e))


if __name__=='__main__':
    main()
