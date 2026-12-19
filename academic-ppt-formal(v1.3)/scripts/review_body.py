"""Inspect explicit preset blue body formatting and locate objects for rendered review."""
import argparse
import json
from collections import Counter
from hashlib import sha256
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile, BadZipFile
from check_pptx_style import presentation_slide_parts
from delivery_preflight import NS, EMU_PER_PT, object_text

ROOT = Path(__file__).resolve().parents[1]


def colors(shape):
    return {node.get('val','').upper() for node in
            shape.findall('p:txBody/a:p/a:r/a:rPr/a:solidFill/a:srgbClr', NS)}


def inspect(root, profile):
    palette = profile['colors']
    blue, red = palette['blue'], palette['red']
    shapes = root.find('p:cSld/p:spTree', NS)
    leads, signals, roles = [], [], Counter()
    for item in shapes:
        typ = item.tag.rsplit('}', 1)[-1]
        if typ == 'pic':
            roles['pictures'] += 1
        if typ == 'graphicFrame':
            roles['data_objects'] += 1
        if typ == 'grpSp':
            roles['groups_to_review'] += 1
        if typ != 'sp':
            continue
        t = object_text(item).strip()
        geom = item.find('p:spPr/a:prstGeom', NS)
        kind = geom.get('prst') if geom is not None else ''
        fill = item.find('p:spPr/a:solidFill/a:srgbClr', NS)
        bg = fill.get('val') if fill is not None else None
        if kind == 'rect' and item.find('p:spPr/a:noFill', NS) is not None:
            stroke = item.find('p:spPr/a:ln/a:solidFill/a:srgbClr', NS)
            if stroke is not None and stroke.get('val') == palette['divider']:
                roles['evidence_frame_candidates'] += 1
        if not t:
            continue
        off = item.find('p:spPr/a:xfrm/a:off', NS)
        if off is None:
            continue
        y = int(off.get('y')) / EMU_PER_PT
        if 68 <= y <= 88 and bg is None:
            leads.append(item)
        if red in colors(item):
            roles['red_text'] += 1
        if kind in ('ellipse', 'rect') and t.isdigit() and bg is not None:
            roles['numbers'] += 1
        if bg == blue:
            roles['blue_fill_with_text'] += 1
        if y > 112 and bg is None and blue in colors(item):
            roles['blue_text_below_lead'] += 1
        if bg == palette['pale_gray'] and y >= 420:
            roles['summary'] += 1
    text = ''
    if len(leads) != 1:
        signals.append('locate_lead_manually')
    else:
        lead = leads[0]
        text = object_text(lead)
        if colors(lead) != {blue}:
            signals.append('check_lead_color')
        runs = [r for r in lead.findall('p:txBody/a:p/a:r', NS)
                if r.findtext('a:t', '', NS).strip()]
        if not runs or any((pr := r.find('a:rPr', NS)) is None or pr.get('sz') != '2400'
                           or pr.get('b') not in ('true','1') for r in runs):
            signals.append('check_24pt_bold')
        bullet = lead.find('p:txBody/a:p/a:pPr/a:buChar', NS)
        font = lead.find('p:txBody/a:p/a:pPr/a:buFont', NS)
        if (bullet is None or bullet.get('char') != 'Ø'
                or font is None or font.get('typeface') != 'Wingdings'):
            signals.append('check_lead_bullet')
    evidence_objects = [key for key in ('pictures', 'data_objects', 'groups_to_review')
                        if roles[key]]
    return dict(lead=text, observed=dict(roles), review=signals,
                evidence_review=evidence_objects)


def report(path, first, last):
    profile = json.loads((ROOT/'references/rich_style_profile.json').read_text('utf8'))
    with ZipFile(path) as z:
        parts = presentation_slide_parts(z)
        if not 1 <= first <= last <= len(parts):
            raise ValueError('Select a valid inclusive range of physical body slides.')
        size = ET.fromstring(z.read('ppt/presentation.xml')).find('p:sldSz', NS)
        if size is None or any(abs(int(size.get(k))/EMU_PER_PT - v) > .1 for k,v in [('cx',960),('cy',540)]):
            raise ValueError('Requires the 960 x 540 pt blue body template.')
        rows = [dict(page=n, **inspect(ET.fromstring(z.read(parts[n-1])),profile))
                for n in range(first,last+1)]
    return dict(delivery_status='NOT_CHECKED', scope='Lead formatting and object inventory only. Use finish_blue.py for new blue work. Review all rendered pages.',
                sha256=sha256(path.read_bytes()).hexdigest(), pages=rows,
                review_counts=dict(Counter(flag for row in rows for flag in row['review'])))


if __name__ == '__main__':
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument('pptx', type=Path)
    cli.add_argument('--body', nargs=2, type=int, required=True, metavar=('FIRST','LAST'))
    args=cli.parse_args()
    try:
        print(json.dumps(report(args.pptx,*args.body),ensure_ascii=False,indent=2))
    except (OSError,ValueError,BadZipFile,ET.ParseError,KeyError) as e:
        cli.error(str(e))
