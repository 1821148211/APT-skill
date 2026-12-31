"""Read-only PPTX audit: slide order, chart fonts/workbooks and line-spacing encoding.

Explicit XML sizes are checked, inherited rendering still requires PowerPoint.
Run: python -X utf8 audit_native_content.py deck.pptx --output audit.json
"""
from pathlib import Path
from zipfile import ZipFile
import argparse
import json
import posixpath
import xml.etree.ElementTree as ET

NS = {
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
    'c': 'http://schemas.openxmlformats.org/drawingml/2006/chart',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
}
PKG = 'http://schemas.openxmlformats.org/package/2006/relationships'


def relations(package, part):
    parent, leaf = posixpath.split(part)
    name = posixpath.join(parent, '_rels', leaf + '.rels')
    if name not in package.namelist():
        return {}
    result = {}
    for item in ET.fromstring(package.read(name)).findall(f'{{{PKG}}}Relationship'):
        target = item.get('Target', '')
        external = item.get('TargetMode') == 'External'
        if not external:
            target = target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.join(parent, target))
        result[item.get('Id')] = {'target': target, 'external': external, 'type': item.get('Type', '')}
    return result


def sizes(root):
    result = []
    for tag in ('rPr', 'defRPr', 'endParaRPr'):
        result.extend(int(item.get('sz')) / 100 for item in root.findall('.//a:' + tag, NS) if item.get('sz'))
    return sorted(set(result))


def chart_label_sizes(chart):
    fallback = chart.find("c:txPr", NS)
    default = sizes(fallback) if fallback is not None else []
    labels = []
    for tag in ("catAx","valAx","dateAx","serAx","legend","title","dLbls","dLbl","dispUnitsLbl","dTable"):
        for node in chart.findall(".//c:"+tag,NS):
            deleted = node.find("c:delete",NS)
            if deleted is not None and deleted.get("val","1") in ("1","true"):
                continue
            labels.append(node)
    if not labels:
        return sizes(chart)
    parents = {child: parent for parent in chart.iter() for child in parent}
    result = set()
    for node in labels:
        effective = set()
        while node is not None and node is not chart:
            for path in ("c:txPr","c:tx"):
                part = node.find(path,NS)
                if part is not None:
                    effective.update(sizes(part))
            if effective:
                break
            node = parents.get(node)
        result.update(effective or default)
    return sorted(result)


def chart_label_fonts(chart):
    """Read explicit role fonts, including chart-level fallbacks used by axes."""
    contexts = ('catAx', 'valAx', 'dateAx', 'serAx', 'legend', 'title', 'dLbls', 'dLbl', 'dispUnitsLbl', 'dTable')
    roots = [node for tag in contexts for node in chart.findall('.//c:' + tag, NS)
             if node.find('c:delete[@val="1"]', NS) is None]
    fallback = chart.find('c:txPr', NS)
    parents = {child: parent for parent in chart.iter() for child in parent}

    def declared(root):
        if root is None:
            return []
        result = []
        for tag in ('defRPr', 'rPr'):
            for props in root.findall('.//a:' + tag, NS):
                faces = {slot: face.get('typeface') for slot in ('latin', 'ea', 'cs')
                         if (face := props.find('a:' + slot, NS)) is not None}
                if faces:
                    result.append(faces)
        return result

    root_fonts = declared(fallback)
    effective = []
    for node in roots:
        values = []
        while node is not None and node is not chart:
            values = declared(node.find('c:txPr', NS)) + declared(node.find('c:tx', NS))
            if values:
                break
            node = parents.get(node)
        effective.extend(values or root_fonts or [{}])
    return effective or root_fonts


def audit(path):
    policy_path = Path(__file__).resolve().parents[1] / 'references' / 'rich_style_profile.json'
    policy = json.loads(policy_path.read_text(encoding='utf-8'))
    chart_points = {policy['text']['chart']['pt'], *policy['text']['chart']['alternates_pt']}
    slides, issues = [], []
    chart_usage = {}
    with ZipFile(path) as package:
        presentation = ET.fromstring(package.read('ppt/presentation.xml'))
        pres_rels = relations(package, 'ppt/presentation.xml')
        for number, item in enumerate(presentation.findall('p:sldIdLst/p:sldId', NS), 1):
            part = pres_rels[item.get('{' + NS['r'] + '}id')]['target']
            root = ET.fromstring(package.read(part))
            rels = relations(package, part)
            page = {'slide': number, 'part': part, 'charts': [], 'tables': len(root.findall('.//a:tbl', NS)), 'pictures': len(root.findall('.//p:pic', NS)), 'textboxes': 0, 'text_spacing': []}
            for shape in root.findall('.//p:sp', NS):
                body = shape.find('p:txBody', NS)
                if body is None:
                    continue
                text = '\n'.join(''.join(t.text or '' for t in p.findall('.//a:t', NS)) for p in body.findall('a:p', NS))
                if not text.strip():
                    continue
                identity = shape.find('p:nvSpPr/p:cNvPr', NS)
                cprops = shape.find('p:nvSpPr/p:cNvSpPr', NS)
                if cprops is not None and cprops.get('txBox') == '1':
                    page['textboxes'] += 1
                for index, para in enumerate(body.findall('a:p', NS), 1):
                    line = para.find('a:pPr/a:lnSpc', NS)
                    if line is None:
                        continue
                    percent, points = line.find('a:spcPct', NS), line.find('a:spcPts', NS)
                    entry = {'shape_id': identity.get('id') if identity is not None else None, 'text': text[:100], 'paragraph': index}
                    if percent is not None:
                        entry['multiple'] = int(percent.get('val')) / 100000
                    if points is not None:
                        entry['fixed_pt'] = int(points.get('val')) / 100
                        if entry['fixed_pt'] <= 2:
                            issues.append({'kind': 'suspicious_fixed_line_spacing', 'slide': number, **entry})
                    page['text_spacing'].append(entry)
            for ref in root.findall('.//c:chart', NS):
                chart_part = rels[ref.get('{' + NS['r'] + '}id')]['target']
                chart = ET.fromstring(package.read(chart_part))
                fonts = chart_label_sizes(chart)
                chart_usage.setdefault(chart_part, []).append(number)
                workbooks = []
                chart_rels = relations(package, chart_part)
                for data in chart.findall('.//c:externalData', NS):
                    relation = chart_rels.get(data.get('{' + NS['r'] + '}id'))
                    if relation:
                        workbooks.append({**relation, 'present': not relation['external'] and relation['target'] in package.namelist()})
                info = {'part': chart_part, 'encoded_sizes_pt': fonts, 'workbooks': workbooks, 'series_count': len(chart.findall('.//c:ser', NS)), 'font_inheritance_requires_native_readback': True}
                page['charts'].append(info)
                invalid = [size for size in fonts if size not in chart_points]
                if invalid:
                    issues.append({'kind': 'chart_encoded_font_outside_profile', 'slide': number,
                                   'part': chart_part, 'sizes_pt': invalid, 'allowed_pt': sorted(chart_points)})
                if not fonts:
                    issues.append({'kind': 'chart_font_unverified', 'slide': number, 'part': chart_part})
                if not workbooks or any(not wb['present'] for wb in workbooks):
                    issues.append({'kind': 'chart_embedded_workbook_unverified', 'slide': number, 'part': chart_part})
            slides.append(page)
    return {'scope': 'Read-only XML audit, excludes chartEx and inherited font resolution. It does not validate actual rendering, edit behavior, cache/workbook equality, scientific correctness or multiline role defaults.', 'passed_encoded_checks': not issues, 'slide_count': len(slides), 'native_chart_count': sum(len(s['charts']) for s in slides), 'native_table_count': sum(s['tables'] for s in slides), 'shared_chart_parts': {part: pages for part, pages in chart_usage.items() if len(pages) > 1}, 'issues': issues, 'slides': slides}


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('pptx')
    parser.add_argument('--output')
    args = parser.parse_args()
    if args.output and Path(args.output).resolve() == Path(args.pptx).resolve():
        parser.error('Output must not overwrite the input PPTX')
    report = audit(args.pptx)
    content = json.dumps(report, ensure_ascii=False, indent=2)
    if args.output:
        Path(args.output).write_text(content, encoding='utf-8')
    print(content)
    raise SystemExit(0 if report['passed_encoded_checks'] else 1)
