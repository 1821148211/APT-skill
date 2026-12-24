"""在专用副本抽验 WPS 后台单字替换、另存及重开。测试输出不得交付。"""
import argparse
from hashlib import sha256
import json
from math import isfinite
from pathlib import Path
import re
import sys
from uuid import uuid4
from zipfile import BadZipFile

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from textbox_geometry import TOLERANCE_PT, fingerprint, open_wps

KINDS = ('text', 'cell', 'notes')
SCOPE = ('WPS 后台每类至多改一个字符，检查所在文本、该字的部分字体属性及对象外框。'
         '表格量整表外框。未测前台实键、增行、图表、组合、全部格式或放映。另存件仅供试验。')


def canonical(text):
    return text.replace('\r\n', '\n').replace('\r', '\n')


def digest(text):
    return sha256(text.encode('utf-8')).hexdigest()


def select(deck, page):
    """Select ordinary text only, skipping fields, merged cells and hidden pages."""
    if page is not None and not 1 <= page <= len(deck.slides):
        raise ValueError(f'实体页 {page} 超出范围 1–{len(deck.slides)}')
    chosen = {}

    def consider(kind, obj, frame, **loc):
        if kind in chosen:
            return
        runs = frame.paragraphs[0].runs
        if not runs:
            return
        original = canonical(frame.text)
        match = re.match(r'[ \t]*([\u4e00-\u9fffA-Za-z0-9])', runs[0].text)
        if not match or not original.startswith(match.group()):
            return
        old = match[1]
        if old.isdigit():
            new = '9' if old != '9' else '8'
        elif old.isascii():
            new = 'X' if old != 'X' else 'Y'
        else:
            new = '测' if old != '测' else '试'
        pos = match.start(1)
        modified = original[:pos] + new + original[pos + 1:]
        chosen[kind] = dict(kind=kind, page=n, shape_id=obj.shape_id, name=obj.name,
                            char=pos + 1, old=old, new=new, before_sha256=digest(original),
                            expected_sha256=digest(modified), **loc)

    for n, slide in enumerate(deck.slides, 1):
        if page is not None and page != n:
            continue
        if slide._element.get('show') in ('0', 'false', 'off'):
            if page is not None:
                raise ValueError(f'实体页 {n} 为隐藏页，本抽验只取可见页')
            continue
        for obj in slide.shapes:
            if 'text' not in chosen and obj.shape_type == MSO_SHAPE_TYPE.TEXT_BOX:
                consider('text', obj, obj.text_frame)
            if 'cell' not in chosen and obj.has_table:
                for i, row in enumerate(obj.table.rows, 1):
                    for j, cell in enumerate(row.cells, 1):
                        if not cell.is_spanned and not cell.is_merge_origin:
                            consider('cell', obj, cell.text_frame, row=i, column=j)
                        if 'cell' in chosen:
                            break
                    if 'cell' in chosen:
                        break
        if 'notes' not in chosen and slide.has_notes_slide:
            notes = slide.notes_slide.notes_placeholder
            if notes is not None:
                consider('notes', notes, notes.text_frame)
        if len(chosen) == len(KINDS):
            break
    return [chosen[k] for k in KINDS if k in chosen]


def unique(matches, item):
    if len(matches) != 1:
        raise ValueError(f"第 {item['page']} 页 {item['kind']} 无法按编号和名称唯一定位")
    return matches[0]


def native_readback(deck, item):
    slide = deck.slides[item['page'] - 1]
    kind = item['kind']
    if kind == 'notes':
        if not slide.has_notes_slide or slide.notes_slide.notes_placeholder is None:
            raise ValueError('另存件缺讲稿占位符')
        shapes = [slide.notes_slide.notes_placeholder]
    else:
        shapes = slide.shapes
    obj = unique([s for s in shapes if s.shape_id == item['shape_id'] and s.name == item['name']], item)
    if kind == 'cell':
        obj = obj.table.cell(item['row'] - 1, item['column'] - 1)
    item['pptx_readback_sha256'] = digest(canonical(obj.text_frame.text))
    if item['pptx_readback_sha256'] != item['expected_sha256']:
        raise ValueError(f"第 {item['page']} 页 {kind} 的 PPTX 文字回读不符")


def live_check(doc, item, edit):
    """Keep all COM references local to this call. Never look at ActivePresentation."""
    n, kind = item['page'], item['kind']
    slide = doc.Slides(n)
    shapes = slide.NotesPage.Shapes if kind == 'notes' else slide.Shapes
    parent = unique([s for s in shapes if int(s.Id) == item['shape_id'] and str(s.Name) == item['name']], item)
    if kind == 'notes' and (int(parent.Type) != 14 or int(parent.PlaceholderFormat.Type) != 2):
        raise ValueError(f'第 {n} 页讲稿不是正文占位符')
    obj = parent.Table.Cell(item['row'], item['column']).Shape if kind == 'cell' else parent

    def observe(stage):
        tr = obj.TextFrame.TextRange
        changed = stage != 'before'
        char = tr.Characters(item['char'], 1)
        text_hash = digest(canonical(str(tr.Text)))
        if (text_hash != item['expected_sha256' if changed else 'before_sha256']
                or str(char.Text) != item['new' if changed else 'old']):
            raise ValueError(f'第 {n} 页 {kind} 在 {stage} 阶段的文字不符')
        font = char.Font
        style = dict(font=str(font.Name), east_asian=str(font.NameFarEast), size_pt=float(font.Size),
                     bold=int(font.Bold), italic=int(font.Italic))
        bounds = [float(getattr(parent, attr)) for attr in ('Left', 'Top', 'Width', 'Height')]
        if kind=='notes' and bounds==[0.0]*4 and isfinite(style['size_pt']) and style['size_pt']>0:
            item.setdefault('review', []).append(dict(stage=stage, reason='WPS 返回全零讲稿占位外框，仅回读文字和字体，外框待核'))
        elif (not all(isfinite(x) for x in [*bounds, style['size_pt']])
                or min(*bounds[2:], style['size_pt']) <= 0):
            raise ValueError(f'第 {n} 页 {kind} 的字号或外框无效')
        item[stage] = dict(text_sha256=text_hash, style=style, bounds_pt=bounds)
        if changed:
            base = item['before']
            fields = [key for key in style if base['style'][key] != style[key]]
            delta = max(abs(x - y) for x, y in zip(base['bounds_pt'], bounds))
            if fields or delta > TOLERANCE_PT:
                item.setdefault('review', []).append(dict(stage=stage, style_changes=fields,
                                                          max_bound_change_pt=round(delta, 5)))

    if edit:
        observe('before')
        obj.TextFrame.TextRange.Characters(item['char'], 1).Text = item['new']
        observe('immediate')
    else:
        observe('reopened')


def probe(source, out, page, report):
    report['source_sha256'] = fingerprint(source)
    try:
        original = Presentation(source)
    except (BadZipFile, KeyError, ValueError) as exc:
        raise ValueError(f'无法读取 {source.name}，请检查 PPTX 格式、加密状态和文件完整性。{exc}') from exc
    samples = select(original, page)
    report['samples'] = samples
    report['skipped'] = [kind for kind in KINDS if not any(x['kind'] == kind for x in samples)]
    if not samples:
        report['status'] = 'NO_TARGET'
        return

    token = uuid4().hex[:12]
    work = out / f'{token}-input.pptx'
    edited = out / f'{token}-edited.pptx'
    report.update(work=work.name, edited=edited.name, stage='WPS 试改')
    with open_wps(source, edit_copy=work) as (app, doc):
        report['renderer'] = f'WPS {app.Version}'
        report['work_sha256'] = fingerprint(work)
        if report['work_sha256'] != report['source_sha256'] or int(doc.Slides.Count) != len(original.slides):
            raise ValueError('试改副本指纹或页数不符')
        for item in samples:
            live_check(doc, item, True)
        report['stage'] = 'WPS 另存'
        if edited.exists() or edited.is_symlink():
            raise ValueError(f'另存路径已存在，拒绝覆盖 {edited}')
        doc.SaveAs(str(edited), 24)
        if Path(doc.FullName).resolve() != edited or not edited.is_file():
            raise ValueError('未确认 WPS 已另存到指定路径')
    del app, doc
    report['stage'] = 'WPS 只读重开'
    report['edited_sha256'] = fingerprint(edited)
    with open_wps(edited) as (app, doc):
        if int(doc.Slides.Count) != len(original.slides):
            raise ValueError('另存件页数变化')
        for item in samples:
            live_check(doc, item, False)
    del app, doc
    report['stage'] = 'PPTX 独立回读'
    reopened = Presentation(edited)
    for item in samples:
        native_readback(reopened, item)
        report['verified'] += 1
    if fingerprint(edited) != report['edited_sha256'] or fingerprint(work) != report['source_sha256']:
        raise ValueError('测试文件指纹在回读时变化')
    report['review'] = [item['kind'] for item in samples if item.get('review')]
    report['stage'] = '完成抽验'
    report['status'] = ('REVIEW' if report['review'] else
                        'PARTIAL' if report['skipped'] else 'READ_BACK')


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('pptx', type=Path, help='已核对的本地 PPTX')
    parser.add_argument('--out', type=Path, required=True, help='全新目录，保留测试副本和 report.json')
    parser.add_argument('--page', type=int, help='仅取指定实体页，默认从可见页选样')
    args = parser.parse_args()
    source, out = args.pptx.resolve(), args.out.resolve()
    if source.suffix.lower() != '.pptx' or not source.is_file():
        parser.error('请输入现有的 PPTX 文件')
    try:
        out.mkdir(parents=True, exist_ok=False)
    except OSError as exc:
        parser.error(f'请指定可写的全新测试目录。{exc}')

    report = dict(status='FAILED', source=source.name, page=args.page, scope=SCOPE, stage='检查输入', verified=0)
    try:
        probe(source, out, args.page, report)
        if fingerprint(source) != report['source_sha256']:
            raise ValueError('源件指纹发生变化，本次结果无效')
        report['original_unchanged'] = True
    except Exception as exc:
        report.update(status='FAILED', error=f'{type(exc).__name__} {exc}', verified=0)
        if 'source_sha256' in report:
            try:
                report['original_unchanged'] = fingerprint(source) == report['source_sha256']
            except OSError:
                report['original_unchanged'] = None

    try:
        with (out / 'report.json').open('x', encoding='utf8') as target:
            json.dump(report, target, ensure_ascii=False, indent=2)
    except OSError as exc:
        parser.error(f'无法保存试改报告，请检查 {out}。{exc}')
    print(report['status'], f"双重回读 {report['verified']} 项", out / 'report.json')
    if report.get('skipped'):
        print('未抽到可用样本', ', '.join(report['skipped']))
    if report.get('review'):
        print('字号、字体属性或外框变化，需复核', ', '.join(report['review']))
    if report['status'] == 'FAILED':
        print(report['stage'], report['error'], file=sys.stderr)
        return 2
    return 0 if report['status'] == 'READ_BACK' else 1


if __name__ == '__main__':
    raise SystemExit(main())
