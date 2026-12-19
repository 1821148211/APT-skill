"""Read the actual saved presentation, never an author's draft. No edits or Office automation."""
import argparse
import json
import math
import re
from pathlib import Path
from hashlib import sha256
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP

TOKEN = re.compile(r"[一-鿿]|[A-Za-z]+(?:[-'][A-Za-z]+)*|[0-9]+(?:\.[0-9]+)?")
_DIGITS = {c:str(i) for i,c in enumerate('零一二三四五六七八九')}
_DIGITS.update({'〇':'0','两':'2'})
_CN = ''.join(_DIGITS)
_NUM = rf'(?:\d+(?:\.\d+)?|[{_CN}十百千万亿]+(?:点[{_CN}]+)?)'
_ALIASES = {
    '摄氏度':'℃','°C':'℃','纳米':'nm','微米':'μm','µm':'μm','毫米':'mm',
    '厘米':'cm','千米':'km','毫伏':'mV','毫安':'mA','安时':'Ah','毫安时':'mAh',
    '千瓦时':'kWh','瓦时':'Wh','千瓦':'kW','瓦':'W','伏':'V','毫欧':'mΩ','欧姆':'Ω',
    '千赫兹':'kHz','兆赫兹':'MHz','赫兹':'Hz','牛顿':'N','牛':'N','毫秒':'ms',
    '千克':'kg','毫克':'mg','兆帕':'MPa','千帕':'kPa','兆字节':'MB','只电芯':'颗',
    '颗电芯':'颗','个样本':'个样本','个百分点':'个百分点','百分比点':'个百分点'
}
_COUNTS = set('次 人 例 组 颗 条 轮 片 件 台 个样本'.split())
_UNITS = set(_ALIASES)|set(_ALIASES.values())|_COUNTS|set('秒 分钟 小时 天 倍 % 度'.split())
_UNIT_EXPR = '|'.join(re.escape(v) for v in sorted(_UNITS,key=lambda a:(-len(a),a)))
VALUE = re.compile(
    rf'(?<![A-Za-z0-9.{_CN}十百千万亿])(?P<sign>[+负正-]?)'
    rf'(?:百分之\s*(?P<psign>[+负正-]?)(?P<percent>{_NUM})|'
    rf'(?P<num>{_NUM})[ \t]*(?P<unit>{_UNIT_EXPR})(?![A-Za-z]))')
_BARE = re.compile(r'(?<![A-Za-z\d.])[+-]?\d+(?:\.\d+)?(?![A-Za-z\d.])|(?<=[A-Za-z])\d+(?:\.\d+)?(?=[％%])')

def _integer(s):
    if all(c in _DIGITS for c in s):
        return ''.join(_DIGITS[c] for c in s)
    for c,n in (('亿',10**8),('万',10000),('千',1000),('百',100),('十',10)):
        if c in s:
            a,b=s.split(c,1)
            if c in b or (not a and c!='十'):
                raise ValueError
            return str(int(_integer(a) or 1)*n+int(_integer(b) or 0))
    raise ValueError

def _mentions(text):
    """Only explicit quantities. Do not try to turn an unlabelled sentence into data."""
    clean=text.replace('％','%').replace('−','-')
    for m in VALUE.finditer(clean):
        s=m['percent'] or m['num']
        before=clean[max(0,m.start()-24):m.start()]
        if len(s)>24 or re.search(r'第\s*$',before):
            continue
        u=_ALIASES.get(m['unit'],m['unit']) if m['unit'] else '%'
        if m['percent']=='百':s='100'
        if not s[0].isdigit():
            head,_,tail=s.partition('点')
            try:s=_integer(head)+('.'+''.join(_DIGITS[x] for x in tail) if tail else '')
            except ValueError:continue
        if u in _COUNTS:
            # Skip discourse counts such as “一次”“第一组”“一至三组”.
            if (s=='1' or (u=='组' and not re.match(r'样本|数据|试验|受试者',clean[m.end():]))
                    or (u=='次' and int(s.split('.')[0])<=2 and not re.search(r'重复|观测|测量|试验|采集|记录|发生|出现',before))
                    or re.search(rf'第[{_CN}十百\d\s]+[至到–—-]\s*$',before)):
                continue
        if s=='1' and u=='天' and before.endswith(('同','另','前','后','每','上','下')):continue
        if u in ('天','小时','分钟','秒') and re.search(r'假设|举例|为例|比如',before+clean[m.end():m.end()+2]):
            continue
        sign=m['sign'] or m['psign'] or ''
        if sign in ('负','-') and not (sign=='-' and re.search(r'\d\s*$',before)):s='-'+s
        yield s,u,m.start(),m.end()

def readings(t):
    return {(s,u) for s,u,_,_ in _mentions(t)}

def _chart_text(shape):
    """Cached labels and numbers only. Never open a linked workbook or infer an axis unit."""
    chunks=[]
    try:
        for s in shape.chart._chartSpace.xpath('.//c:ser'):
            chunks.extend(v.text or '' for v in s.xpath('./c:tx//c:v|./c:cat//c:v'))
            for data in s.xpath('./c:val|./c:xVal|./c:yVal|./c:bubbleSize'):
                pct=any(re.search(r'(?<!\\)%',v.text or '') for v in data.xpath('.//c:formatCode'))
                for v in data.xpath('.//c:pt/c:v'):
                    try:val=Decimal(v.text or '')
                    except InvalidOperation:continue
                    if val.is_finite() and abs(val.adjusted())<100:
                        chunks.append(format(val*100 if pct else val,'f')+('%' if pct else ''))
    except (ValueError,KeyError,AttributeError,InvalidOperation,NotImplementedError):
        pass
    return '\n'.join(chunks)

def _example(text,start,end):
    left=max(text.rfind(c,0,start) for c in '。！？；\n')+1
    right=re.search(r'[。！？；\n]',text[end:])
    return text[max(left,start-16):end+min(18,right.start() if right else 18)].strip()

def _repeated(text):
    """Find likely paste seams without treating parallel clauses as a speech error."""
    prev=''
    for part in re.split(r'[。！？；\n]+',text):
        sentence=re.sub(r'\s+','',part)
        if len(sentence)>=8 and sentence==prev:
            yield sentence[:42]
        prev=sentence
        for clause in re.split(r'[，,、：:]',sentence):
            if len(clause)<8:continue
            norm=re.sub('[个的了]','',clause)
            if re.search(r'([一-鿿]{4,18})\1|([一-鿿]{5,18})(?:再用|根据|按照|用|由|把|按|以)\2',norm):
                yield clause[:64]

def _same(value,read):
    # A presenter may round a more precise table or chart value for speech.
    if value==read:return True
    if read.as_tuple().exponent<0 and value.as_tuple().exponent<read.as_tuple().exponent:
        try:return value.quantize(read,rounding=ROUND_HALF_UP)==read
        except InvalidOperation:pass
    return False

def _level_changes(speech,visible):
    """Only ask when the page explicitly links two levels and the speech says 'by'."""
    mentions=list(_mentions(speech))
    for (a,u,_,end),(b,v,start,stop) in zip(mentions,mentions[1:]):
        gap=speech[end:start]
        if u!=v or u in _COUNTS or len(gap)>18 or re.search('[。！？；]',gap):continue
        if not re.search(r'(?:增加|减少|提高|降低|上升|下降|增长|减小)了\s*$',gap):continue
        for line in visible.splitlines():
            refs=list(_mentions(line))
            for (first,x,_,i),(second,y,j,_) in zip(refs,refs[1:]):
                if u==x==y and Decimal(a)==Decimal(first) and Decimal(b)==Decimal(second):
                    if re.search(r'至|到|→|新增|变为|现为|改为',line[i:j]):
                        yield '核对变化量与新读数，讲稿「'+_example(speech,start,stop)+'」，页面「'+line[max(0,i-14):j+14]+'」'
                        break
            else:continue
            break

def _numbers(page,visible,written,occurrences):
    spoken=page['notes']
    if not spoken:return
    bare={Decimal(s) for s in _BARE.findall(visible.replace('−','-')) if len(s)<25}
    checks=[]
    seen=set()
    for s,u,start,end in _mentions(spoken):
        v=Decimal(s)
        if (v,u) in seen:continue
        seen.add((v,u))
        if any(u==b and _same(x,v) for x,b in written):continue
        other=any(abs(x)==abs(v) and ({u,b}=={'%','个百分点'} or (u==b and x*v<0)) for x,b in written)
        if other:
            page['review'].append('回查符号或单位与所指对象 '+s+u)
        elif any(_same(x,v) for x in bare):
            continue
        elif (v,u) in occurrences:
            page.setdefault('other_pages',[]).append(dict(value=s+u,pages=occurrences[(v,u)]))
            continue
        checks.append(dict(value=s+u,excerpt=_example(spoken,start,end)))
    page['notes_only']=sorted(c['value'] for c in checks)
    if checks:page['number_context']=checks
    for excerpt in dict.fromkeys(_repeated(spoken)):
        page['review'].append('疑似改稿叠句，请连读「'+excerpt+'」')
    page['review'].extend(dict.fromkeys(_level_changes(spoken,visible)))

def objects(shapes):
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    for shape in shapes:
        if shape.shape_type==MSO_SHAPE_TYPE.GROUP:
            yield from objects(shape.shapes)
        elif shape.has_text_frame:
            yield 'text',shape.text
        elif shape.has_table:
            rows=[[c.text.strip() for c in r.cells] for r in shape.table.rows]
            for i,title in enumerate(rows[0] if rows else []):
                unit=re.search(r'[（(]\s*('+_UNIT_EXPR+r')\s*[）)]\s*$',title)
                if not unit:continue
                for row in rows[1:]:
                    if re.fullmatch(r'[+−-]?\d+(?:\.\d+)?',row[i]):
                        row[i]+=' '+unit[1]
            yield 'table','\n'.join(' '.join(row) for row in rows)
        elif shape.has_chart:
            yield 'chart',_chart_text(shape)
        elif shape.shape_type==MSO_SHAPE_TYPE.PICTURE:
            yield 'picture',''

def _reading_length(text):
    """A second timing scenario for number-heavy Chinese speech, not a correction."""
    def digits(token):
        head,sep,frac=token.partition('.')
        cost=len(frac)+bool(sep)
        if len(head)>4 or len(head)==1 or head.startswith('0'):
            return len(head)+cost
        gap=False
        for i,digit in enumerate(head):
            if digit=='0':
                gap=True
                continue
            if gap:cost+=1
            gap=False
            cost+=1
            if i+1<len(head):cost+=1
            if not i and digit=='1' and len(head)==2:cost-=1
        return cost
    units={'mm':2,'cm':2,'μm':2,'µm':2,'nm':2,'kg':2,'mL':2,'MPa':2,'Hz':2,
           'kHz':3,'ms':2,'min':2,'°C':3,'℃':3,'%':3,'％':3,'‰':3,'±':2,
           '≈':3,'×':1,'÷':2,'≥':4,'≤':4,'=':2}
    cost=0
    for m in re.finditer(r'\d+(?:\.\d+)?|°C|[μµ]m|[一-鿿]|[a-zA-Z]+|[℃%％‰±≈×÷≥≤=]',text):
        word=m.group()
        if word in units:cost+=units[word]
        elif word[0].isdigit():
            cost+=len(word) if len(word)==4 and text[m.end():].startswith('年') else digits(word)
        elif word.isupper() and len(word)<=5:cost+=len(word)
        else:cost+=1
    return cost


def _schedule(path,shown):
    obj=json.loads(Path(path).read_text('utf-8-sig'))
    seq=obj.get('budget') if isinstance(obj,dict) else None
    if (not isinstance(seq,list) or len(seq)!=len(shown) or
        any(type(x)!=int or x<0 for x in seq) or sum(seq)<1):
        raise ValueError('task 的 budget 须按实际放映顺序逐页填写非负整数秒数，不含隐藏页')
    if 'seconds' in obj and (type(obj['seconds'])!=int or sum(seq)>obj['seconds']):
        raise ValueError('请先核对 task 中总时长和逐页计划之和')
    return seq,obj.get('seconds')


def script_text(report):
    """Export verbatim speaker notes of visible slides only. Do not fill missing speech."""
    def clock(seconds):return f'{seconds//60:02d}:{seconds%60:02d}'
    pages=[row for row in report['pages'] if not row['hidden']]
    if not pages or not any(row['notes'] for row in pages):
        raise ValueError('没有可导出的演讲者备注，请先写讲稿并保存到演示文稿')
    lines=['# 逐页讲稿','']
    if report.get('schedule'):
        lines+=['按放映顺序列出，时间为计划，包含读图和停顿。','']
    for row in pages:
        heading='## 第 '+str(row['page'])+' 页'
        if 'scheduled_start' in row:
            heading+='　'+clock(row['scheduled_start'])+'–'+clock(row['scheduled_end'])
        if row.get('slide_heading'):heading+='　'+row['slide_heading']
        lines.extend((heading,'',row['notes'].replace('\v','\n') or '（本页无演讲者备注）',''))
    return '\n'.join(lines)


def evaluate(path,*,rate=220,pause=0,minutes=None,pdf=None,task=None):
    from pptx import Presentation
    from collections import Counter
    if any(type(v) not in (int,float) or not math.isfinite(v) for v in (rate,pause,minutes if minutes is not None else 1)) or rate<=0 or pause<0 or (minutes is not None and minutes<=0):
        raise ValueError('语速、目标分钟数需为正数，逐页停顿秒数不能为负')
    deck=Presentation(path)
    pages=[]
    screens={}
    for index,slide in enumerate(deck.slides,1):
        hidden=slide._element.get('show','1').lower() in ('false','0','off')
        notes=slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
        speech=notes.text.strip() if notes is not None else ''
        items=list(objects(slide.shapes))
        visible='\n'.join(t for _,t in items)
        page=dict(page=index,hidden=hidden,objects=dict(Counter(k for k,_ in items)),
                  notes=speech,tokens=len(TOKEN.findall(speech)),review=[])
        primary=next((s for s in slide.shapes if s.has_text_frame and s.text.strip() and
                      (s.name.startswith('cover_title_') or s.name in ('空白起稿页面标题','cover_title','portable_cover_title'))),None)
        if primary is None:primary=slide.shapes.title
        if primary is not None and primary.has_text_frame:
            title=' '.join(primary.text.split())
            if 0<len(title)<=84:page['slide_heading']=title
        if not speech:page['review'].append('无讲稿，核实是否留作停顿')
        if not visible.strip():page['review'].append('无可提取文字，核对原图和可编辑性')
        screens[index]=visible
        pages.append(page)
    report=dict(deck_sha256=sha256(Path(path).read_bytes()).hexdigest(),pages=pages,
                estimate='中文每字、连续西文词或数字各计一单位。按指定速度和每页停顿估算，隐藏页不计，未实讲。notes_only 提醒核对未匹配的显式读数，number_context 给原句，other_pages 单列其他可见页有同值同单位的读数。按正文、表格、图表缓存和可选 PDF 文字比对，未识别图内文字。同页裸数也可匹配。表头单位、同值异物、四舍五入和口头补算仍需人工核实。',
                units_per_minute=rate,pause_seconds=pause,minutes_requested=minutes)
    seconds=0
    for row in pages:
        if not row['hidden']:
            sec=row['tokens']*60/rate+pause
            seconds+=sec
            row.update(seconds=round(sec,1),end_seconds=round(seconds,1))
    report['estimated_seconds']=round(seconds,1)
    shown=[row for row in pages if not row['hidden']]
    if task is not None:
        sequence,limit=_schedule(task,shown)
        start=0
        for v,row in zip(sequence,shown):
            row.update(budget_seconds=v,scheduled_start=start,scheduled_end=start+v)
            start+=v
        report['schedule']=dict(planned_seconds=start,limit_seconds=limit,
            task_sha256=sha256(Path(task).read_bytes()).hexdigest())
        if minutes is None and limit:
            minutes=limit/60
            report['minutes_requested']=minutes
        elif limit and abs(minutes*60-limit)>.01:
            report['schedule']['review']='命令行与 task 时限不同，以下按命令行估读，另核原任务。'
    pressure=[]
    total=0
    for row in shown:
        spoken=_reading_length(row['notes'])
        span=spoken*60/rate+pause
        total+=span
        row.update(spoken_units=spoken,spoken_seconds=round(span,1))
        if 'budget_seconds' in row:
            delta=span-row['budget_seconds']
            row['spoken_difference_seconds']=round(delta,1)
            if delta>.05 and row['notes']:
                pressure.append((delta,row['page']))
    report['spoken_estimate']=dict(seconds=round(total,1),
        over_budget_pages=[n for delta,n in sorted(pressure,reverse=True)],
        scope='第二种中文估读。展开阿拉伯数字、小数、部分单位和运算符，短大写缩写按字母计。外语、公式及特殊读法仍须试讲。按预算提示可能过长的页，不能代替计时。')
    speech_time=sum(r['tokens'] for r in shown)*60/rate
    fixed=len(shown)*pause
    report['pace_range']=dict(faster_seconds=round(speech_time/1.1+fixed,1),
        slower_seconds=round(speech_time/.9+fixed,1),
        basis='语速比设定值快或慢 10%，每页停顿不变。仅作敏感性估计，不是实测区间。')
    if minutes is not None:
        report['remaining_seconds']=round(minutes*60-seconds,1)
        if shown and max(report['pace_range']['slower_seconds'],total)>minutes*60:
            target=max(pressure)[1] if pressure else max(shown,key=lambda r:r['spoken_units'])['page']
            what=('按设定语速估读已超时。' if seconds>minutes*60 else
                  '中文读出数字时可能超时。' if total>minutes*60 else '放慢一成可能超时。')
            report['timing_review']=what+(
                f"先试讲第 {target} 页，计入读图、推导与停顿。优先删重复报数，保留会改变判断的条件。")
    if pdf:
        import pymupdf
        report['pdf_sha256']=sha256(Path(pdf).read_bytes()).hexdigest()
        with pymupdf.open(pdf) as doc:
            target=pages if len(doc)==len(pages) else [r for r in pages if not r['hidden']]
            if len(doc)!=len(target):raise ValueError('PDF 页数与全部页和放映页均不符，核对版本与隐藏页')
            report['pdf_scope']='按页序试配，仍须核同版。字号按原稿宽度折算，仅筛查可提取字形，可能含上下标和页注。'
            for k,(pg,row) in enumerate(zip(doc,target),1):
                row['pdf_page']=k
                spans=[s for b in pg.get_text('dict',flags=0)['blocks'] for l in b.get('lines',[]) for s in l['spans'] if s['text'].strip()]
                row['small_text']=[s['text'][:60] for s in spans if s['size']*deck.slide_width.pt/pg.rect.width<11.5][:10]
                screens[row['page']]+='\n'+'\n'.join(s['text'] for s in spans)
    occurrences={}
    written={n:{(Decimal(s),u) for s,u in readings(t)} for n,t in screens.items()}
    for row in shown:
        n=row['page']
        for value in written[n]:occurrences.setdefault(value,[]).append(n)
    for row in pages:
        n=row['page']
        _numbers(row,screens[n],written[n],occurrences)
    return report

def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('pptx',type=Path)
    p.add_argument('--pdf',type=Path)
    p.add_argument('--rate',type=float,default=220)
    p.add_argument('--pause',type=float,default=0)
    p.add_argument('--minutes',type=float)
    p.add_argument('--task',type=Path,help='本稿任务文件，按 budget 核逐页计划')
    p.add_argument('--script',type=Path,help='把放映页原备注及可选的计划时间写到新的 .md 文件')
    p.add_argument('-o','--out',type=Path)
    args=p.parse_args()
    try:
        result=evaluate(args.pptx,rate=args.rate,pause=args.pause,minutes=args.minutes,pdf=args.pdf,task=args.task)
        text=json.dumps(result,ensure_ascii=False,indent=2)
        if args.out or args.script:
            from run import write_outputs
            targets=[]
            if args.out:targets.append((args.out,text.encode('utf8')))
            if args.script:
                if args.script.suffix.lower()!='.md':p.error('--script 文件名须以 .md 结尾')
                targets.append((args.script,script_text(result).encode('utf8')))
            write_outputs(targets)
            if args.out:print('讲稿与逐页核对已写入',args.out)
            if args.script:print('放映页备注已写入',args.script,'请逐页核实，检查缺稿和备查文字。')
            speech=result['spoken_estimate']
            print('估读秒数',result['estimated_seconds'],'中文数字展开估读',speech['seconds'],'尚未实讲')
            if speech['over_budget_pages']:print('优先试讲可能挤占下一页时间的页码',speech['over_budget_pages'])
            if result.get('schedule',{}).get('review'):print(result['schedule']['review'])
            if 'timing_review' in result:print(result['timing_review'])
            for page in result['pages']:
                if page['hidden']:continue
                hints=list(page['review'])
                if page.get('notes_only'):hints.append('核口述读数 '+'、'.join(page['notes_only'][:6]))
                if hints:print('第',page['page'],'页',*hints)
        else:print(text)
    except (ValueError,OSError,KeyError,ImportError) as e:p.error(str(e))
    except Exception as e:
        if type(e).__name__ in ('PackageNotFoundError','BadZipFile','FileDataError','EmptyFileError'):
            p.error('读不到演示文稿或 PDF，请核对路径、文件格式和完整性。'+str(e))
        raise
if __name__=='__main__':main()
