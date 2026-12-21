"""Record the maker's review of the actual final file pair. Never infer scientific correctness."""
import argparse,json,re
from pathlib import Path
from finish_blue import read,dump,fingerprint,compact,focus_matches
from final_review import alert_groups,form,check_prose,repeated_lists,repeated_panels,specific_label,evidence_locator

class ReviewIssues(ValueError):
    """Keep distinct failures for a local report. Bound the terminal summary."""
    def __init__(self,issues):
        self.issues=list(dict.fromkeys(issues))
        rows=[' '.join(msg.split()) for msg in self.issues[:10]]
        summary=[f'本次复核未通过，共查到 {len(self.issues)} 项问题。']
        summary.extend(row[:160]+('…' if len(row)>160 else '') for row in rows)
        self.summary='\n'.join(summary)
        if len(self.issues)>len(rows) or any(len(row)>160 for row in rows):
            summary.append('仅列摘要。flow deliver 的完整清单见本次失败步骤的 data.issues。独立复核命令可加 --issues。')
        super().__init__('\n'.join(summary))


def _check(issues,fn,*args,where='',**kwargs):
    """Only combine independent validation failures. Never supply a missing answer."""
    try:
        return fn(*args,**kwargs)
    except ReviewIssues as exc:
        issues.extend(where+message for message in exc.issues)
    except ValueError as exc:
        issues.append(where+str(exc))


def _alert_at(report,key):
    a=report['review'][int(key)-1]
    loc=[f'alerts {key}']
    if not isinstance(a,dict):return loc[0]
    if a.get('slide') is not None:loc.append(f"第{a['slide']}页")
    elif a.get('slides'):loc.append(f"第{a['slides']}页")
    kind=a.get('kind')
    ids=next((a[k] for k in ('shape_id','shape','pair','shapes','ids','figures','links') if a.get(k) is not None),None)
    if kind=='review_reading_axis' and a.get('shape') is not None:
        ids=[issue['shape'] for head,issue in zip(alert_groups(report),report['review']) if head==str(key)]
    if ids is None:
        part={'review_table_purpose':'table','review_plot_reading':'picture','review_relation':'picture',
              'review_shared_basis':'picture','review_local_targets':'picture','review_pale_labels':'pale_label'}.get(kind)
        ids=report.get('inspection',{}).get(str(a.get('slide')),{}).get('parts',{}).get(part)
    if ids is not None:loc.append(f'对象{ids}')
    if a.get('figures') and a.get('notes'):loc.append(f"解读{a['notes']}")
    if kind:loc.append(kind)
    return ' '.join(loc)


def _fields(issues,where,supplied,expected,*,alert_report=None):
    """Report missing and extra keys together, then check the remaining fields."""
    if not isinstance(supplied,dict):
        issues.append(where+' 需要完整的对象记录')
        return
    for key in expected:
        if key in supplied:
            yield key,supplied[key]
        elif alert_report is not None:
            issues.append(_alert_at(alert_report,key)+' 缺观察记录')
        else:
            issues.append(where+' 缺少 '+key)
    for key in supplied:
        if key not in expected:issues.append(where+' 多出 '+key)


def image_comparison(report,page,parts,read):
    # Coordinates refer to the full original, even for selected panels.
    if len(parts)!=7:
        return None
    base,position,shape,xy,subject,value,comparison=[s.strip() for s in parts]
    source=page.get('image_sources',{}).get(shape)
    if not source or not shape.isdecimal() or not any(
            o['role']=='picture' and o['id']==int(shape) and o.get('box')
            and o['box'][2]*o['box'][3]>32000 for o in page['objects']):
        return None
    if (not re.fullmatch('[a-f0-9]{64}',source['original']) or
            report.get('inputs',{}).get(source['input_key'],{}).get('sha256')!=source['original']):
        return None
    if not re.fullmatch(r'(?:0(?:\.\d+)?|1(?:\.0+)?),(?:0(?:\.\d+)?|1(?:\.0+)?)',xy):
        return None
    simple=lambda s:re.sub(r'\s+','',s).lower()
    if (min(len(re.sub(r'[\W_]+','',s)) for s in (base,position,comparison))<4
            or not specific_label(subject) or not re.search(r'\d',value)
            or simple(subject) not in simple(read)
            or not re.search(r'(?<![\d.+−-])'+re.escape(simple(value))+r'(?![\d.])',simple(read))):
        return None
    return (simple(base),simple(position)),(simple(subject),simple(value))

def check_panels(report,notes):
    def norm(t):
        return re.sub(r'[\W_]+','',str(t or '')).lower()
    issues=[]
    for rows in repeated_panels(report):
        shared=None
        anchors=[]
        image_values=set()
        reads=set()
        missing=[]
        active=[]
        for n,page,labels in rows:
            k=str(n)
            exc=notes.get('exceptions',{}).get(k,'')
            if exc.startswith('用户指定同版：') and len(exc.split('：',1)[1].strip())>=8: continue
            active.append(n)
            read=norm(page.get('read'))
            unique=[norm(o['text']) for o in page['objects'] if o.get('text') and
                    o['role'] not in ('source','header','heading','summary_label')]
            others=[norm(o.get('text')) for m,p,_ in rows if m!=n for o in p['objects']]
            def grounded(t):
                return any(v[j:j+4] in t and not any(v[j:j+4] in z for z in others)
                           for v in unique for j in range(len(v)-3))
            parts=exc.removeprefix('图内对照：').split('｜') if exc.startswith('图内对照：') else []
            binding=image_comparison(report,page,parts,page.get('read') or '')
            if binding:
                common,datum=binding
                if datum in image_values:
                    missing.append(n)
                image_values.add(datum)
                anchors.append(common)
            identity=re.sub(r'\s+','',page['read']).lower() if binding else read
            if identity in reads or (not binding and not grounded(read)): missing.append(n)
            reads.add(identity)
            h=norm(notes.get('pages',{}).get(k,{}).get('hierarchy'))
            fixed={(i,norm(o['text'])):o['box'][:2] for i,o in enumerate(labels)
                   if specific_label(o.get('text')) and norm(o['text']) in h}
            shared=fixed if shared is None else {key:pos for key,pos in shared.items()
                   if key in fixed and all(abs(a-b)<=12 for a,b in zip(pos,fixed[key]))}
            if len(parts)==3 and all(len(norm(p))>=4 for p in parts) and grounded(norm(parts[2])):
                anchors.append(tuple(map(norm,parts[:2])))
            elif parts and not binding:
                missing.append(n)
        if len(active)<3: continue
        compare_all=len(anchors)==len(active) and len(set(anchors))==1
        if missing or ((image_values or len({name for i,name in shared})<2) and not compare_all):
            detail=f'逐页依据不全或重复 {sorted(set(missing))}' if missing else '未找到两个固定的具体对照或全组一致的图内依据'
            issues.append(f'第 {active} 页重复图文说明结构，{detail}。重排并重验，确需固定比较见 tools.md 图文复用检查。')
    if issues:raise ReviewIssues(issues)

def check_endings(report,notes):
    reasons={}
    issues=[]
    for i,a in enumerate(report.get('review',[]),1):
        if a.get('kind')!='review_page_takeaway': continue
        n=a['slide']
        if n not in report.get('body_pages',[]): continue
        reply=notes['alerts'][str(i)]
        # Compare the justification, allowing a shared factual preamble.
        tail=re.split(r'[。！？!?\n]+',reply.strip().rstrip('。！？!?'))[-1]
        key=re.sub(r'[\W_]+','',tail)
        if len(key)>=12: reasons.setdefault(key,set()).add(n)
    for pages in reasons.values():
        if len(pages)>=3:
            issues.append(f'第 {sorted(pages)} 页灰条复核末句相同。共同事实写在前面，末句说明本页撤条会造成的具体误解。若无新增判断，撤条重验。')
    if issues:raise ReviewIssues(issues)

def _quote_key(text):
    # Spaces between numbers distinguish two readings. Keep that boundary.
    return compact(re.sub(r'(?<=\d)\s+(?=\d)', '\u241f', text))


def quote_in_table(quote, tables):
    # Compare whole adjacent cells on one row. Never concatenate across cell boundaries.
    tokens=[compact(t) for t in quote.split()]
    if not tokens:return False
    for table in tables:
        for row in table:
            cells=[_quote_key(c) for c in row]
            for i in range(len(cells)):
                v=0
                for cell in cells[i:]:
                    if not cell:break
                    start=v
                    while v<len(tokens) and len(_quote_key(' '.join(tokens[start:v])))<len(cell):v+=1
                    if _quote_key(' '.join(tokens[start:v]))!=cell:break
                    if v==len(tokens):return True
    return False

def _bar_quotes(report,k,idx,pptx,pdf):
    """Only bound, visible category/value pairs in a single-series native bar plot."""
    from decimal import Decimal,ROUND_HALF_UP,localcontext
    from xml.etree import ElementTree as ET
    from review_story import chart_entries,label_key,CHART_NS
    page=report['inspection'][k]
    bound={(label_key(a),label_key(b),Decimal(str(v)))
           for e in page.get('evidence',[]) if str(e.get('item'))==idx
           for a,b,v in e.get('bound_readings',[]) if type(v) in (int,float)}
    ids={o['id'] for o in page['objects'] if o['role']=='chart'}
    if not bound or len(ids)!=1 or not report.get('strict_file_passed'):
        return set()
    if (not pptx.is_file() or not pdf.is_file() or fingerprint(pptx)!=report['pptx']
            or fingerprint(pdf)!=report['pdf']):
        raise ValueError('图表引文须用本轮同版 PPTX 与 PDF 复核')
    from pptx import Presentation
    import pymupdf
    deck=Presentation(pptx)
    hits=[]
    with pymupdf.open(pdf) as doc:
        pg=doc[report['visible_pages'].index(int(k))]
        sx,sy=deck.slide_width.pt/pg.rect.width,deck.slide_height.pt/pg.rect.height
        lines=[(label_key(''.join(t['text'] for t in line['spans'])),
                (line['bbox'][0]+line['bbox'][2])*sx/2,(line['bbox'][1]+line['bbox'][3])*sy/2)
               for block in pg.get_text('dict',flags=0)['blocks'] for line in block.get('lines',[])
               if any(t['size']*sy>=13.5 for t in line['spans'])]
        for sh in deck.slides[int(k)-1].shapes:
            if sh.shape_id not in ids or not sh.has_chart or sh.rotation:continue
            xml=ET.fromstring(sh.chart.part.blob)
            plot=xml.find('c:chart/c:plotArea/c:barChart',CHART_NS)
            if (plot is None or len(plot.findall('c:ser',CHART_NS))!=1
                    or plot.find('c:grouping[@val="clustered"]',CHART_NS) is None
                    or plot.find('c:dLbls/c:showVal[@val="1"]',CHART_NS) is None
                    or plot.find('.//c:dLbl',CHART_NS) is not None):continue
            orient=plot.find('c:barDir',CHART_NS)
            if orient is None or orient.get('val') not in ('bar','col'):continue
            axis=1 if orient.get('val')=='col' else 2
            pattern=plot.find('c:dLbls/c:numFmt',CHART_NS)
            fmt=pattern.get('formatCode','') if pattern is not None else ''
            if not re.fullmatch(r'0(?:\.0{1,10})?%?',fmt):continue
            places=len(fmt.rstrip('%').partition('.')[2])
            x,y,w,h=sh.left.pt,sh.top.pt,sh.width.pt,sh.height.pt
            inside=[row for row in lines if x<=row[1]<=x+w and y<=row[2]<=y+h]
            for series,category,value in chart_entries(sh.chart):
                name=label_key(category)
                if (label_key(series),name,Decimal(value)) not in bound:continue
                with localcontext() as ctx:
                    ctx.prec=60
                    ctx.rounding=ROUND_HALF_UP
                    display=format(Decimal(value),f'.{places}'+('%' if fmt.endswith('%') else 'f'))
                # A tick, legend, other bar or out-of-box label cannot supply the value.
                aligned=[(a,b) for a in inside if a[0]==name for b in inside
                         if b[0]==display and abs(a[axis]-b[axis])<=2
                         and abs(a[3-axis]-b[3-axis])>6]
                if len(aligned)==1:hits.append((name,display))
    return {p for p in hits if hits.count(p)==1}


def _readout_pairs(page,idx):
    """A registered reading must have one visible heading directly over its value."""
    from review_story import label_key
    if not page.get('units',{}).get('reading'):return set()
    kept={label_key(v) for e in page.get('evidence',[]) if str(e.get('item'))==idx
          for key in e.get('keep',[]) for v in (key if isinstance(key,list) else [key])}
    lines={label_key(t) for t in page['lines']}
    def items(role):
        return [(label_key(o['text']),o['box']) for o in page['objects']
                if o['role']==role and o.get('box') and o.get('text') and label_key(o['text']) in lines]
    titles=items('pale_label')
    pairs=[]
    for value,(x,y,w,h) in items('result'):
        if value not in kept:continue
        above=[name for name,(u,v,a,b) in titles if abs(x+w/2-u-a/2)<=1 and v+b<=y and y-v<=90]
        if len(above)==1:pairs.append((above[0],value))
    return {(name,value) for name,value in pairs if sum(n==name for n,_ in pairs)==1}


def _reader_quotes(quotes,words,tables,pairs=()):
    """Keep object boundaries. A single digit or isolated character is not an excerpt."""
    from review_story import label_key
    substantive=False
    i=0
    while i<len(quotes):
        q=quotes[i].strip()
        if not q:return False
        tokens=q.split()
        following=(label_key(q),label_key(quotes[i+1])) if i+1<len(quotes) else None
        if pairs and any((label_key(''.join(tokens[:j])),label_key(''.join(tokens[j:]))) in pairs
                         for j in range(1,len(tokens))):
            substantive=True
        elif following in pairs:
            i+=1
            substantive=True
        elif following and any(a==following[0] for a,b in pairs) and any(b==following[1] for a,b in pairs):
            return False
        elif focus_matches(_quote_key(q),words,split_runs=False) or quote_in_table(q,tables):
            chars=''.join(c for c in compact(q) if c.isalnum())
            substantive|=(len(chars)>=2 and any(c.isalpha() for c in chars)) or bool(re.search(r'\d[%‰°Ω]|°[CF]',compact(q)))
        else:
            return False
        i+=1
    return substantive


def first_look(folder,report,*,pptx=None,pdf=None):
    from final_review import questions
    path=folder/'reader'/'response.json'
    if not path.is_file():raise ValueError('缺原始读者记录')
    data=read(path)
    expected=questions(report)
    if not isinstance(data,dict):raise ValueError('先完成 reader/response.json')
    issues=[]
    if data.get('mode') not in ('independent','self'):
        issues.append('mode 按实际记录 independent 或 self')
    elif report.get('review_version')==3 and report.get('independent_reader') and data['mode']!='independent':
        issues.append('本任务要求独立初读，请提供真实独立读者记录')
    seen=set()
    for k,replies in _fields(issues,'pages',data.get('pages'),expected):
        page=report['inspection'][k]
        tables=[o['cell_rows'] for o in page['objects'] if o.get('cell_rows')]
        words=[_quote_key(v) for o in page['objects'] if not o.get('cell_rows') and o['role'] not in
               ('header','source','heading','summary_label','picture','chart') and o.get('text')
               for v in o.get('text_segments',[o['text']])]
        if report.get('mode')=='custom':
            cells={compact(c) for grid in tables for row in grid for c in row}
            words=[_quote_key(t) for t in page['lines'] if compact(t) not in cells]
        for idx,row in _fields(issues,f'第{k}页原始读者问题',replies,expected[k]):
            prompt=expected[k][idx]
            where=f'第{k}页追问{idx}'
            if not isinstance(row,dict) or row.get('question')!=prompt:
                issues.append(where+' 不可更改问题')
                continue
            revision=row.get('revision')
            if revision!='':
                if not isinstance(revision,str) or not revision.strip():
                    issues.append(where+' revision 缺失、为 null 或格式无效。请读者判读，确认无需返工填空字符串 ""，需返工写明问题')
                else:
                    issues.append(where+' 有读者返工意见，保留本轮，修订后重验')
                continue
            if not all(isinstance(row.get(s),str) and compact(row[s]) for s in ('answer','quote')):
                issues.append(where+' 缺答案或主体依据')
                continue
            answer=compact(row['answer'])
            if answer==compact(prompt) or unfinished(answer) or answer in seen:
                issues.append(where+' 需按实际观察独立作答')
            seen.add(answer)
            quotes=row['quote'].split('｜')
            pairs=_readout_pairs(page,idx)
            if not _reader_quotes(quotes,words,tables,pairs):
                pairs|=_bar_quotes(report,k,idx,pptx or folder/'deck.pptx',pdf or folder/'deck.pdf')
                if not _reader_quotes(quotes,words,tables,pairs):
                    issues.append(where+' quote 须摘自主体短语，不能只摘单字或裸数。表格取同一行相邻整格，格间留空格，保留符号和单位。多处用全角 ｜ 隔开。见 tools.md 读者复核。')
    if issues:raise ReviewIssues(issues)
    return dict(mode=data['mode'],response=fingerprint(path))


def check_reader(report,notes):
    if not report.get('reader_test'):
        return
    issues=[]
    for k,page in report['inspection'].items():
        row=notes['pages'].get(k)
        for e in page.get('evidence',[]):
            if not e.get('ask'):
                continue
            where=f'pages {k} evidence'
            if not isinstance(row,dict) or not isinstance(row.get('evidence'),str) or not compact(row['evidence']):
                issues.append(where+' 缺观察记录')
                break
            answer=_quote_key(row['evidence'])
            facts=any(focus_matches(_quote_key(v),[answer],split_runs=False) for v in e.get('facts',[]) if compact(v))
            bound=any((compact(left) in answer or compact(top) in answer)
                      and focus_matches(_quote_key(str(v)),[answer],split_runs=False)
                      for left,top,v in e.get('bound_readings',[]) if compact(str(v)))
            if not (facts or bound):
                issues.append(f"{where} 追问{e.get('item','')} 见 read-through.txt 引文定位，核对后引用。{evidence_locator(e)}。回答 {e['ask']}")
    for i,a in enumerate(report['review'],1):
        if a.get('kind')!='review_problem':
            continue
        where=_alert_at(report,i)
        reply=notes['alerts'].get(str(i))
        if not isinstance(reply,str) or not compact(reply):
            issues.append(where+' 缺观察记录')
            continue
        fields=[s.strip() for s in reply.split('｜')]
        if len(fields)!=5:
            issues.append(where+' 填 已知页号｜原词｜缺口页号｜原词｜后文怎样回答')
            continue
        first,u,second,v,link=fields
        if not link or not all(specific_label(t) for t in (u,v)) or compact(u)==compact(v):
            issues.append(where+' 已有认识与尚缺的判断要能区分，并说明后文如何回答')
        for k,phrase in [(first,u),(second,v)]:
            page=report['inspection'].get(k,{})
            if not any(str(n)==k for n in report['body_pages']) or not any(
                    o['role'] not in ('source','header') and compact(phrase) in compact(o['text'])
                    for o in page.get('objects',[])) or not any(
                    compact(phrase) in compact(line) for line in page.get('lines',[])):
                issues.append(f'{where} 请摘第{k}页可见正文中一行内的原词，勿只引页眉或来源')
    if issues:raise ReviewIssues(issues)


def _cell_line(text):
    # Map space width only. Never delete gaps or change signs, units or digits.
    return text.strip().replace('\u3000',' ')


def check_grounding(report,notes):
    if not report.get('grounded_review'):
        return
    issues=[]
    for i,a in enumerate(report['review'],1):
        kind=a.get('kind')
        if kind not in ('review_source_rows','review_source_claim','review_unbound_cells',
                        'review_content_extent','review_table_purpose'):continue
        where=_alert_at(report,i)
        value=notes['alerts'].get(str(i))
        if not isinstance(value,str) or not compact(value):
            issues.append(where+' 缺观察记录')
            continue
        if kind in ('review_source_rows','review_source_claim'):
            reply=compact(value)
            rows={r for gap in a.get('omitted',[]) for r in gap['rows']}
            rows.update(x['row'] for x in a.get('findings',[]) if 'row' in x)
            missing=sorted(r for r in rows if compact(r) not in reply)
            if missing:issues.append(f'{where} 缺行名 {missing}。请逐行核对原件，实错返工重验')
            continue
        if kind=='review_unbound_cells':
            from review_story import label_key
            reply=label_key(value)
            missing=sorted({h for _,h,_ in a['cells'] if h not in reply})
            if missing:issues.append(f'{where} 缺列名 {missing}。请逐列核对未绑定工况')
            continue
        page=report['inspection'][str(a['slide'])]
        parts=[v.strip() for v in value.split('｜')]
        if kind=='review_content_extent' and report.get('review_version')==3 and len(parts)==3:
            parts.insert(1,','.join(map(str,a['margins_pt'])))
        if len(parts)!=4 or not all(parts) or len(set(parts))!=4:
            count=3 if kind=='review_content_extent' and report.get('review_version')==3 else 4
            issues.append(f'{where} 按 tools.md 留白与表格复核写 {count} 段，使用全角 ｜ 分隔，各段不空、不重复')
            continue
        table=kind=='review_table_purpose'
        key=_cell_line if table else str.strip
        if key(parts[0]) not in [key(v) for v in page['lines']]:
            issues.append(f'{where} 第 1 段须照录本页实排的一整行，表格取表内数据格')
            continue
        if kind=='review_content_extent':
            if parts[1].replace(' ','')!=','.join(map(str,a['margins_pt'])):
                issues.append(f'{where} margins_pt 与实测不符')
        else:
            tables=[o for o in page['objects'] if o['role']=='table'
                    and (a.get('shape') is None or o.get('id')==a['shape'])]
            grids=[o['cell_rows'] for o in tables if o.get('cell_rows')]
            if not tables or (grids and not any(_cell_line(parts[0])==_cell_line(cell)
                                for grid in grids for row in grid[1:] for cell in row)):
                issues.append(f'{where} 引文请保留对应格的数字、符号及单位，取表头下整格且须在实排一行内，勿跨格拼接')
            if not grids and parts[0] not in [v.strip() for v in page['lines']]:
                issues.append(f'{where} 缺独立表格单元记录，请按实排原样摘录')
            if tables and not grids and not any(compact(parts[0]) in compact(o['text']) for o in tables):
                issues.append(f'{where} 请引用表内数据格')
    if issues:raise ReviewIssues(issues)


def require_layout(report,notes):
    from final_review import composition_runs
    problems=list(composition_runs(report,notes.get('exceptions')))
    if report.get('visual_pass'):
        from final_review import unit_prompt
        for n in report.get('body_pages',[]):
            key=str(n)
            message=unit_prompt(report['inspection'].get(key,{}))
            exc=notes.get('exceptions',{}).get(key,'')
            if message and not (exc.startswith('用户指定同版：') and len(exc.split('：',1)[1].strip())>=8):
                problems.append(f'第 {n} 页需调整证据结构。{message}')
    _check(problems,check_endings,report,notes)
    _check(problems,check_panels,report,notes)
    for run in repeated_lists(report):
        exceptions=notes.get('exceptions',{})
        if all(str(exceptions.get(str(n),'')).startswith('用户指定同版：') and
               len(str(exceptions[str(n)]).split('：',1)[1].strip())>=8 for n in run):
            continue
        problems.append(f'第 {run} 页连续整页编号且无固定对读组题。请按证据重排或合页并重验，普通说明不能关闭。见 tools.md 连续编号页。')
    if problems:raise ReviewIssues(problems)


def check_retell(value,page):
    check_prose('初读复述',value,'展望' if page.get('discussion') else '')
    def norm(t):
        return re.sub(r'[\W_]+','',t).lower()
    if any(norm(value)==norm(o['text']) for o in page['objects'] if o['role'] in ('heading','header','paper_summary','summary_label')):
        raise ValueError('请用听众自己的话复述，勿复制页眉、总述或结论条')

def unfinished(value):
    # Preserve negative scientific findings. Look for a review action or an
    # explicit status, keeping sentence boundaries and the subject intact.
    text=re.sub(r'[ \t　]+','',value.lower())
    return bool(re.search(
        r'todo|待复核|尚未复核|未检查|需返工|待返工|待修(?:改|复|订)?|待补(?:充|齐)?|待核(?!解释|假设|变量|样本)(?:查|实|对|验)?|待查|待验(?!证集)'
        r'|(?:复核|复查|审查|审核|验收|检查|校验|核对|结案|终审|审阅)(?:状态)?[：:]?(?:仍|尚)?未通过'
        r'|(?:^|[，,。；;：:\n])(?:仍|尚)?未通过(?:$|[，,。；;！!]|复核|复查|验收|审核|检查|终审)'
        r'|(?:本页|此页|本项|该项|第[一二三四五六七八九十0-9]+页|检查项|报告|工作稿|交付件|状态)(?:仍|尚)?未通过'
        r'|未通过(?:本轮|本次|最终)?(?:复核|复查|审核|终审|结案|审阅|文件检查|实页检查|样式检查)',text))


def evidence_decision(report,notes):
    """A recorded disposition is not a certification of scientific truth."""
    info=report['source_audit']
    if report['revision_scope']:
        return dict(status='scoped',coverage='仅局改范围，未重核全稿')
    item=notes['whole']['counterexample']
    if not isinstance(item,dict) or set(item)!={'status','basis','changes'}:
        raise ValueError('请在 whole.counterexample 记录状态、依据和受影响实页，不能只描述反例')
    status=item['status']
    if status=='unresolved':raise ValueError('关键反证仍未解决，请修订受影响的页面后重验')
    if status not in ('resolved','qualified','none_identified'):
        raise ValueError('反证状态选 resolved、qualified、none_identified 或 unresolved')
    basis=item['basis']
    if not isinstance(basis,str) or len(compact(basis))<8 or unfinished(basis):
        raise ValueError('请写明核对的材料位置和处理依据')
    changes=item['changes']
    if not isinstance(changes,dict) or (status=='none_identified')!= (not changes):
        raise ValueError('已修正或限定的结论须引用实际页号及页面原句，未发现反证时 changes 留空对象')
    if status=='none_identified' and re.search('与.{0,12}矛盾|推翻|存在反例|可作为.{0,10}反例|尚未解决',basis) and not re.search('未发现|不构成|不存在|没有发现',basis):
        raise ValueError('反证记录与未发现状态不一致，请核实并处置')
    from review_story import claim_cues
    issues=[]
    for key,phrase in changes.items():
        page=report['inspection'].get(key)
        if (not page or (int(key) not in report['body_pages'] and page['role']!='opening') or not isinstance(phrase,str)
            or len(compact(phrase))<4 or not focus_matches(phrase,[compact(t) for t in page['lines']],split_runs=False)):
            issues.append(f'changes 第{key}页请引用修订或限定后的实排原句')
        elif key in info['claims'] and claim_cues([phrase]):
            issues.append(f'changes 第{key}页不能仅复述原断言，请引用实页中的限定或修正')
    # A negative passage near a matching strong claim is only a cue. A reviewer
    # can explain a different population, comparison or negated quotation.
    flagged={str(n) for ref in info['refs'] if ref['check_context'] for n in ref['slides']
             if str(n) in info['claims']}
    if flagged and status=='none_identified':
        # A reference to a specific source passage is necessary to dismiss a cue.
        for key in sorted(flagged,key=int):
            refs=[r for r in info['refs'] if int(key) in r['slides'] and r['check_context']]
            cited=set(re.findall(r'(?<![\d.])(\d+)\s*页',basis))
            cited.update(re.findall(r'\b(?:page|p\.)\s*(\d+)\b',basis,re.I))
            if not any(str(p) in cited for ref in refs for p in ref['check_context']):
                issues.append(f'第{key}页存在相反语境线索，请在 basis 中注明已核的原文页码并说明判断')
    if flagged and changes:
        for key in sorted(flagged,key=int):
            if key not in changes:
                issues.append(f'changes 第{key}页仍需引用处理反证后的实页限定或修正，不能仅复述原断言')
    if issues:raise ReviewIssues(issues)
    # Preserve legacy schemas for reports predating page-level coverage.
    if 'coverage' in info:
        counts={k:sum(v[k] for v in info['coverage'].values()) for k in ('decisions','rates','direct')}
    else:
        counts=dict(decisions=sum('passed' in row for x in info['refs'] for row in x.get('rates',[])),
                    rates=sum(len(x.get('rates',[])) for x in info['refs']),
                    direct=sum(x['checked']=='cell' for x in info['refs']))
    return dict(status=status,changed_pages=sorted(changes),bound_sources=len({x['input'] for x in info['refs']}),
                quotes=sum(x['checked']=='quote' for x in info['refs']),
                **({'source_pages':info['coverage']} if info.get('coverage') else {}),
                strong_claim_pages=sorted(info['claims']),coverage=('仅核登记的原值、占比或通过标记。条件和结论由复核者判断'
                          if any(v.get('checked')=='rate' for v in info['refs'])
                          else '仅核登记原值及来源定位。未复算占比或判断准入' if any(v.get('checked')=='cell' for v in info['refs'])
                          else '仅校验登记文件、定位和可抽取引文，语义由复核者判断'
                          if info['refs'] else '未绑定原件，程序未核原文'),
                **{('direct_cells' if k=='direct' else k):v for k,v in counts.items() if v})



def close(folder,pptx=None,pdf=None,*,verify=False):
    report=read(folder/'review.json')
    if (report.get('geometry') or {}).get('draft_only'):
        raise ValueError('中间复查不可结案。取消 --draft-from 全量重验')
    try:
        notes=read(folder/'decisions.json')
    except json.JSONDecodeError as exc:
        raise ValueError(f'decisions.json 第{exc.lineno}行第{exc.colno}列格式错误。{exc.msg}') from exc
    if not isinstance(notes,dict):raise ValueError('decisions.json 须保留本轮完整记录结构')
    draft=report.get('status')=='COVER_PENDING_REVIEW_REQUIRED'
    if draft:
        if (report['mode']=='custom' or not report['pending'] or
            not all(isinstance(m,dict) and m.get('kind')=='strict_unfilled_required_field'
                    and m.get('role') in ('presenter','date') and m.get('slide')==1 for m in report['pending'])
            or read(folder/'strict.json')['issues']!=report['pending']):
            raise ValueError('仅限封面姓名或日期待填的原生工作稿')
    modern=report.get('review_version')==3
    if not modern and not (verify and report.get('review_version')==2):
        raise ValueError('旧版仅供 --verify 追溯，请重新终审以生成新版记录')
    if report['blocks'] or (not draft and (report.get('status')!='REVIEW_REQUIRED' or report['pending'])):
        raise ValueError('修复阻塞和缺项后重新导出。旧报告须重验')
    if report.get('reader_review')!=2 and not verify:
        raise ValueError('旧报告缺初读复盘，请用现行 finish_blue.py 重验')
    custom=report['mode']=='custom'
    if not custom and ((not draft and not report['strict_file_passed']) or report['content_review']['status']!='MANUAL_REVIEW'):
        raise ValueError('须通过本轮严格检查并对照提纲')
    if notes.get('report')!=fingerprint(folder/'review.json'):
        raise ValueError('记录不属于本轮报告')
    for key,path in [('pptx',pptx or folder/'deck.pptx'),('pdf',pdf or folder/'deck.pdf')]:
        if fingerprint(path)!=report[key] or notes.get(key)!=report[key]:
            raise ValueError(key+' 已改变，重验最终文件')
    for key,item in report['inputs'].items():
        if fingerprint(Path(item['path']))!=item['sha256']:
            raise ValueError(key+' 已变化，复查依据并重验')
    for key,digest in report['artifacts'].items():
        if fingerprint(folder/key)!=digest:
            raise ValueError('复核材料已变更 '+key)
    if not custom:
        from textbox_geometry import verify as verify_geometry
        geometry=Path(report['inputs']['geometry']['path']) if 'geometry' in report['inputs'] else folder/'geometry.json'
        if not geometry.is_file() or read(geometry).get('draft_only') or read(geometry).get('scope') is not None or verify_geometry(pptx or folder/'deck.pptx',geometry)['geometry_consistency']!='PASS':
            raise ValueError('须提供本稿实际测量记录。使用 --pdf 时附 --geometry')
    issues=[]
    first=None
    if report.get('first_look'):
        first=_check(issues,first_look,folder,report,pptx=pptx,pdf=pdf,where='reader/response.json ')
    mode=first['mode'] if first else 'not_recorded'
    if modern and report.get('independent_reader') and not report.get('first_look'):
        issues.append('本任务要求独立初读，请提供真实独立读者记录')
    decision=_check(issues,validate_notes,report,notes,verify=verify)
    if issues:raise ReviewIssues(issues)
    result=dict(status='SCOPED_REVIEW_RECORDED' if report['revision_scope'] else
                'CUSTOM_REVIEW_RECORDED' if custom else 'REVIEW_RECORDED',
                pptx=report['pptx'],pdf=report['pdf'],report=notes['report'],
                decisions=fingerprint(folder/'decisions.json'),pages=len(notes['pages']),alerts=len(notes['alerts']),
                transitions=len(notes['transitions']),exceptions=notes['exceptions'],
                scope='只核记录完整与文件匹配。论证、读图、原稿保护、实键编辑及外发另按实际范围说明。')
    if report.get('edit_roundtrip'):
        result['edit_roundtrip']=report['edit_roundtrip']
    if first:result['first_look']=first
    if modern:
        result.update(evidence=decision,reader_mode=mode,editable_behavior=report.get('editable_behavior','NOT_TESTED'))
    if draft:
        result.update(status='DRAFT_REVIEW_RECORDED',cover_pending=report['pending'])
    if verify:
        if read(folder/'closure.json')!=result:
            raise ValueError('记录已变化，重新复核并在新目录结案')
    else:
        dump(folder/'closure.json',result)
    return result


def validate_notes(report,notes,*,verify=False):
    """Check a single form in memory. File identity is verified separately in close()."""
    modern=report.get('review_version')==3
    issues=[]
    # Accept an intact legacy form as a whole, never a mixture of both formats.
    pages=notes.get('pages')
    detailed=any(isinstance(row,dict) and set(row)&{'omissions','wording','visual_read'}
                 for row in pages.values()) if isinstance(pages,dict) else False
    expected=form(report,detailed=detailed)
    wanted=set(expected)|{'report'}
    if set(notes)!=wanted:
        issues.append(f'decisions.json 记录字段不符，缺少 {sorted(wanted-set(notes))}，多出 {sorted(set(notes)-wanted)}')
    for key in ('pending','rework'):
        if notes.get(key)!=[]:issues.append(key+' 仍有待验、返工项或字段不符，需先处理再重验')
    decision=None
    if modern and (report['revision_scope'] or
                   isinstance(notes.get('whole'),dict) and 'counterexample' in notes['whole']):
        decision=_check(issues,evidence_decision,report,notes,where='whole.counterexample ')
    seen={}
    templates={}
    def observation(value,where):
        if not isinstance(value,str) or not compact(value):
            issues.append(where+' 缺观察记录')
            return
        key=re.sub(r'[\W_]+','',compact(value).lower())
        core=re.sub(r'第?[一二三四五六七八九十百零〇两\d]+[页项号处组]|\d+|通过|未发现(?:任何)?问题|没有(?:任何)?问题|没问题|无问题|无异常|无误|合格|本页|本项|均符合|各项|已检查|检查完毕|无需修改|符合要求|已核对|已确认|正常|全部|均已|核查完毕|符合规范','',key)
        template=re.sub(r'第?[一二三四五六七八九十百零〇两\d]+(?:页|项|条|号|处|组)','',key)
        if not verify:
            # An object number alone cannot distinguish repeated stock replies.
            # Keep actual names, measurements and observations outside this narrow vocabulary.
            bare=re.sub(r'(?:对象|原图|图表|分图|图|文本框|框|提醒)第?[一二三四五六七八九十百零〇两\d]+[a-z]?'
                        r'|第?[一二三四五六七八九十百零〇两\d]+张(?:幻灯片|图)', '',template)
            if not re.sub(
                    r'(?:未|没有)发现(?:任何)?问题|无需修改|符合要求|符合规范|已[经]?|均已|均|全部|所有|各项|逐一|逐项'
                    r'|复查|复核|核查|核实|检查|审核|校验|确认|通过|完成|完毕|无误|无异常|没问题|无问题'
                    r'|本页|本项|内容|位置|正确|清晰|可读|版面|坐标|刻度|工作|正常|和|中|的|且','',bare):
                core=''
        prior=seen.get(key) or templates.get(template)
        if unfinished(value):
            issues.append(where+' 有待验或返工表述，核实并处理后重验')
        elif len(compact(value))<8 or len(core)<4 or len(set(core))<4:
            issues.append(where+' 观察过短或空泛，请写明位置、观察和依据')
        elif prior:
            issues.append(f'{where} 与 {prior} 重复，须逐项说明实际依据')
        else:
            seen[key]=templates[template]=where
    for group in ('pages','transitions','whole','alerts'):
        for key,row in _fields(issues,group,notes.get(group),expected[group],
                               alert_report=report if group=='alerts' else None):
            where=_alert_at(report,key) if group=='alerts' else f'{group} {key}'
            if modern and group=='whole' and key=='counterexample':
                if isinstance(row,dict) and 'basis' in row:observation(row['basis'],where+' basis')
                continue
            if group!='pages':
                observation(row,where)
                if group=='whole' and key=='first_read' and isinstance(row,str):
                    _check(issues,check_prose,'全稿连讲',row,'展望' if any(p.get('discussion') for p in report['inspection'].values()) else '',where=where+' ')
                continue
            for field,value in _fields(issues,where,row,expected[group][key]):
                if field=='quote':
                    lines=report['inspection'][key]['lines']
                    if not isinstance(value,str) or len(compact(value))<min(4,max((len(compact(t)) for t in lines),default=4)) or not any(
                            compact(value) in compact(line) for line in lines):
                        issues.append(where+' quote 从 read-through.txt 本页实排的一行摘连续短语，至少四字符，短页按最长行。图像内的字无法匹配。')
                else:
                    observation(value,where+' '+field)
                    if field=='retell' and isinstance(value,str):
                        _check(issues,check_retell,value,report['inspection'][key],where=where+' retell ')
    exceptions=notes.get('exceptions')
    if not isinstance(exceptions,dict) or not exceptions.keys()<=expected['pages'].keys():
        issues.append('exceptions 按复核页登记当次明确例外')
    if isinstance(exceptions,dict):
        for key,value in exceptions.items():observation(value,'exceptions '+key)
    if isinstance(notes.get('alerts'),dict):
        _check(issues,check_grounding,report,notes)
        if isinstance(pages,dict):
            _check(issues,check_reader,report,notes)
    if not issues or (isinstance(exceptions,dict) and all(isinstance(s,str) for s in exceptions.values())
                      and isinstance(pages,dict) and all(isinstance(r,dict) for r in pages.values())
                      and isinstance(notes.get('alerts'),dict) and expected['alerts'].keys()<=notes['alerts'].keys()
                      and all(isinstance(s,str) for s in notes['alerts'].values())):
        if not verify or report.get('visual_pass'):_check(issues,require_layout,report,notes)
    if issues:raise ReviewIssues(issues)
    return decision

def deliver(folder,pptx,pdf,destination):
    """The old function cannot establish the production chain."""
    raise ValueError('旧结案只能核对审阅。请通过 run.py flow deliver 从本次执行记录交付')


if __name__=='__main__':
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument('folder',type=Path)
    ap.add_argument('--pptx',type=Path,required=True,help='Actual final PowerPoint path')
    ap.add_argument('--pdf',type=Path,required=True,help='Actual export of the final file')
    ap.add_argument('--verify',action='store_true',help='Recheck the recorded closure without writing')
    ap.add_argument('--deliver',type=Path,help='旧入口仅提示迁移。使用 run.py flow deliver')
    ap.add_argument('--issues',action='store_true',help='Save all form errors to a new local JSON file on failure')
    a=ap.parse_args()
    if a.deliver:
        ap.error('独立结案只能证明复核记录。正式交付须用 run.py flow deliver 本轮记录 新目录，先用 flow status 查已执行阶段。历史文件对可用 --verify 回读。')
    try:
        print(json.dumps(close(a.folder,a.pptx,a.pdf,verify=a.verify),ensure_ascii=False))
    except ReviewIssues as exc:
        message=str(exc)
        if a.issues:
            from uuid import uuid4
            target=a.folder/f'review-issues-{uuid4().hex[:12]}.json'
            try:
                dump(target,dict(count=len(exc.issues),issues=exc.issues))
                message=exc.summary+f'\n本次问题已另存 {target}'
            except OSError as err:
                message=exc.summary+f'\n问题清单未能保存 {err}'
        ap.error(message)
    except (ValueError,KeyError,OSError,TypeError,AttributeError) as exc:
        ap.error(str(exc))


