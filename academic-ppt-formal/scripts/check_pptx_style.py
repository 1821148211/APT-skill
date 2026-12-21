"""Check actual PPTX invariants; visual alignment still requires rendered review."""
from contextlib import nullcontext
from pathlib import Path
from zipfile import BadZipFile, ZipFile
import xml.etree.ElementTree as E
import argparse, json, re
from delivery_preflight import object_identity, preflight, relationships

NS={'a':'http://schemas.openxmlformats.org/drawingml/2006/main','p':'http://schemas.openxmlformats.org/presentationml/2006/main'}

def visible_paint(node):
    if node is None or node.find('a:noFill',NS) is not None:return False
    paints=[node.find('a:'+tag,NS) for tag in ['solidFill','gradFill','pattFill','blipFill']]
    return any(p is not None and not any(a.get('val')=='0' for a in p.findall('.//a:alpha',NS)) for p in paints)


def matches_label(item,slide,identity,text):
    if item.get('kind')!='shape_label' or item.get('slide')!=slide or item.get('text')!=text:return False
    if 'shape_id' not in item and 'name' not in item:return False
    return ('shape_id' not in item or str(item['shape_id'])==identity.get('id')) and ('name' not in item or item['name']==identity.get('name'))


def presentation_slide_parts(package):
    """Resolve slide parts in presentation order, excluding unused template pages."""
    document_relationship_namespace = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    presentation = E.fromstring(package.read('ppt/presentation.xml'))
    targets = relationships(package, 'ppt/presentation.xml')
    parts = []
    for slide in presentation.findall('p:sldIdLst/p:sldId', NS):
        rel_id = slide.get(f'{{{document_relationship_namespace}}}id')
        kind, target, external = targets.get(rel_id, ('', '', False))
        if kind != 'slide' or external or not target:
            raise ValueError(f'Invalid presentation slide relationship: {rel_id}')
        parts.append(target)
    return parts


def review_delivery_text(package, slide_parts=None):
    """Find likely placeholders on slides in presentation order, excluding notes."""
    patterns = [
        re.compile(r'\bEnter\s+Text\b', re.IGNORECASE),
        re.compile(r'Please\s+enter\s+the\s+title\s+here', re.IGNORECASE),
        re.compile(r'Click\s+to\s+input\s+the\s+thesis\s+theme', re.IGNORECASE),
        re.compile(r'^\s*(?:单击此处(?:添加|输入)|(?:请)?在此输入)(?:标题|副标题|文本|正文|内容)\s*[。…]*\s*$'),
        re.compile(r'^\s*Click\s+to\s+add\s+(?:a\s+)?(?:title|subtitle|text)\s*$', re.IGNORECASE),
        re.compile(r'〈放入[^〉]*〉'),
        re.compile(r'(?:Respondent|Instructor)\s*[:：]\s*XX\b', re.IGNORECASE),
    ]
    review_items = []
    if slide_parts is None:
        slide_parts = presentation_slide_parts(package)
    for slide_number, part in enumerate(slide_parts, start=1):
        if part not in package.namelist() or not package.getinfo(part).file_size:
            continue
        slide = E.fromstring(package.read(part))
        for paragraph in slide.findall('.//a:p', NS):
            text = ''.join(node.text or '' for node in paragraph.findall('.//a:t', NS))
            if any(pattern.search(text) for pattern in patterns):
                review_items.append({
                    'slide': slide_number,
                    'kind': 'possible_template_placeholder',
                    'text': text,
                })
    return review_items


def textbox_format(body):
    """Read explicitly encoded text formatting for a manifest declaration."""
    body_props = body.find('a:bodyPr', NS)
    font_points = []
    line_spacing = []
    for paragraph in body.findall('a:p', NS):
        if not any((node.text or '').strip() for node in paragraph.findall('.//a:t', NS)):
            continue
        spacing = paragraph.find('a:pPr/a:lnSpc/a:spcPct', NS)
        line_spacing.append(int(spacing.get('val')) / 100000 if spacing is not None else None)
        for run in paragraph:
            if run.tag not in {f"{{{NS['a']}}}r", f"{{{NS['a']}}}fld"}:
                continue
            text = run.find('a:t', NS)
            if text is None or not (text.text or '').strip():
                continue
            props = run.find('a:rPr', NS)
            size = props.get('sz') if props is not None else None
            if size is None:
                default = paragraph.find('a:pPr/a:defRPr', NS)
                size = default.get('sz') if default is not None else None
            font_points.append(int(size) / 100 if size is not None else None)
    return {
        'font_pt': font_points,
        'line_spacing': line_spacing,
        'auto_grow': body_props is not None and body_props.get('wrap', 'square') == 'square'
                    and body_props.find('a:spAutoFit', NS) is not None,
    }


def compare_textbox_format(declaration, actual, issues):
    for field in ('font_pt', 'line_spacing', 'auto_grow'):
        if field not in declaration:
            continue
        value = actual['format'][field]
        expected = declaration[field]
        if field == 'auto_grow' or (field == 'line_spacing' and isinstance(expected, list)):
            matches = value == expected
        elif field == 'font_pt' and isinstance(expected, list):
            # A mixed-size declaration lists the sizes that must actually appear.
            matches = bool(value) and set(value) == set(expected)
        else:
            matches = bool(value) and all(item == expected for item in value)
        if not matches:
            issues.append({'kind': 'textbox_' + field + '_mismatch', 'slide': actual['slide'],
                           'text': actual['text'], 'expected': expected, 'actual': value})


def table_edge_style(cell, side):
    line = cell.find(f'a:tcPr/a:ln{side}', NS) if cell is not None else None
    if line is None:
        return 'absent'
    if line.get('w') == '0' or line.find('a:noFill', NS) is not None:
        return 'hidden'
    dash = line.find('a:prstDash', NS)
    if line.find('a:custDash', NS) is not None or (dash is not None and dash.get('val') != 'solid'):
        return 'other'
    color = line.find('a:solidFill/a:srgbClr', NS)
    if color is not None:
        if len(color):  # A color transform may affect color or visibility.
            return 'unresolved'
        return 'black' if color.get('val', '').upper() == '000000' else 'other'
    if any(line.find(f'a:{tag}', NS) is not None for tag in ('gradFill', 'pattFill', 'blipFill')):
        return 'other'
    return 'unresolved'


def check_table_edges(table, slide, table_number, issues, review_items):
    rows = [row.findall('a:tc', NS) for row in table.findall('a:tr', NS)]
    location = {'slide': slide, 'table': table_number}
    if not rows or any(len(row) != len(rows[0]) for row in rows) or any(
        cell.get('hMerge') in {'1', 'true'} or cell.get('vMerge') in {'1', 'true'}
        or int(cell.get('gridSpan', '1')) > 1 or int(cell.get('rowSpan', '1')) > 1
        for row in rows for cell in row
    ):
        review_items.append({'kind': 'merged_or_irregular_table_grid', **location})
        return

    for row, cells in enumerate(rows):
        for column, cell in enumerate(cells):
            # Inspect each physical edge once. An interior edge has two possible owners.
            edges = [
                ('R', cells[column + 1] if column + 1 < len(cells) else None, 'L'),
                ('B', rows[row + 1][column] if row + 1 < len(rows) else None, 'T'),
            ]
            if column == 0:
                edges.append(('L', None, 'R'))
            if row == 0:
                edges.append(('T', None, 'B'))
            for side, neighbor, opposite in edges:
                styles = {table_edge_style(cell, side), table_edge_style(neighbor, opposite)}
                edge = {**location, 'row': row + 1, 'column': column + 1, 'side': side}
                if 'other' in styles or styles <= {'absent', 'hidden'}:
                    issues.append({'kind': 'table_border_not_black', **edge})
                elif 'unresolved' in styles:
                    review_items.append({'kind': 'table_border_style_unresolved', **edge})


def revision_protected_nodes(root, original, objects, version):
    from strict_delivery import indexed_nodes, revision_projection

    old_nodes = indexed_nodes(original)
    scoped_ids = {item["shape_id"]: item for item in objects if "shape_id" in item}
    scoped_names = {item["name"]: item for item in objects if "name" in item}
    protected = set()
    declared = set()
    for shape_id, node in indexed_nodes(root).items():
        name = object_identity(node).get("name")
        old = old_nodes.get(shape_id)
        scope = scoped_ids.get(shape_id) or scoped_names.get(name)
        if scope is not None:
            changes = set(scope.get("allowed_changes", []))
            if (version == 2 and old is not None and not scope.get("normalize_style")
                    and not changes & {"text_style", "fill_stroke", "add"}
                    and revision_projection(node, changes) == revision_projection(old, changes)):
                protected.update(node.iter())
            else:
                declared.update(node.iter())
        elif old is not None and E.tostring(node) == E.tostring(old):
            protected.update(node.iter())
    return protected - declared


def check(path,manifest=None,delivery=False,contract=None,strict=False,baseline=None,legacy_contract=False):
    issues=[]; sizes=set(); boxes=[]; cells=0; tables=0; labels=0; used_labels=set(); ancillary_sizes=set(); ancillary_fractional=[]
    review_items = []
    native_chart_data = None
    evidence_review = []
    slide_font_sizes = set()
    template_font_sizes = set()
    expected=json.loads(Path(manifest).read_text(encoding='utf-8-sig')) if manifest else []
    delivery_contract = json.loads(Path(contract).read_text(encoding='utf-8-sig')) if contract else None
    strict = strict or (isinstance(delivery_contract, dict) and 'schema_version' in delivery_contract)
    if strict and delivery_contract is None:
        return {'passed': False, 'issues': [{'kind': 'strict_contract_invalid', 'error': 'strict delivery requires a contract'}]}
    if baseline is not None and not strict:
        return {'passed': False, 'issues': [{'kind': 'strict_contract_invalid', 'error': '--baseline requires a strict contract'}]}
    version = delivery_contract.get('schema_version') if isinstance(delivery_contract, dict) else None
    if version == 1 and not legacy_contract:
        return {'passed': False, 'issues': [{'kind': 'strict_legacy_contract_opt_in_required'}]}
    if legacy_contract and version != 1:
        return {'passed': False, 'issues': [{'kind': 'strict_legacy_contract_wrong_version'}]}
    if not isinstance(expected,list):raise ValueError('Object manifest must be an array')
    for item in expected:
        if not isinstance(item,dict) or item.get('kind','textbox') not in {'textbox','shape_label'} or not isinstance(item.get('slide'),int) or not isinstance(item.get('text'),str):
            raise ValueError('Each manifest item needs kind textbox|shape_label, integer slide and text')
        if item.get('kind')=='shape_label' and 'shape_id' not in item and 'name' not in item:
            raise ValueError('A shape label must identify shape_id or name')
    revision = (strict and isinstance(delivery_contract, dict)
                and delivery_contract.get("mode") == "revision" and baseline is not None)
    original = ZipFile(baseline) if revision else nullcontext()
    with ZipFile(path) as z, original as previous:
        slide_parts = presentation_slide_parts(z)
        if delivery or contract or strict:
            issues.extend(preflight(z, slide_parts, None if strict else delivery_contract))
        if strict:
            from strict_delivery import SHAPE_LABEL_ROLES, strict_preflight, work_chart_data
            profile_path = Path(__file__).resolve().parents[1] / 'references' / 'rich_style_profile.json'
            profile = json.loads(profile_path.read_text(encoding='utf-8'))
            try:
                issues.extend(strict_preflight(z, slide_parts, delivery_contract, baseline, profile, evidence_review))
                for row in evidence_review:
                    review_items.extend({"slide": row["slide"], "kind": reason} for reason in row["review"])
                if version == 2:
                    native_chart_data = work_chart_data(z, slide_parts, delivery_contract, previous, issues, review_items)
            except (ValueError, OSError, KeyError, E.ParseError) as exc:
                return {'passed': False, 'issues': [{'kind': 'strict_contract_invalid', 'error': str(exc)}]}
        slide_numbers = {part:i for i,part in enumerate(slide_parts,1)}
        page_size = E.fromstring(z.read('ppt/presentation.xml')).find('p:sldSz', NS)
        previous_parts = set(previous.namelist()) if previous is not None else set()
        delivery_review_items = review_delivery_text(z, slide_parts) if delivery else []
        for name in z.namelist():
            if not(name.startswith('ppt/') and name.endswith('.xml')):continue
            if re.fullmatch(r'ppt/slides/slide\d+\.xml',name) and name not in slide_numbers:continue
            if not z.getinfo(name).file_size:
                continue
            part_bytes = z.read(name)
            r=E.fromstring(part_bytes)
            slide_contract = (delivery_contract or {}).get('slides', {}).get(str(slide_numbers.get(name)), {}) if strict else {}
            roles = slide_contract.get('objects', [])
            protected = set()
            if name in previous_parts:
                old_bytes = previous.read(name)
                if part_bytes == old_bytes and not roles:
                    protected = set(r.iter())
                elif name in slide_numbers:
                    protected = revision_protected_nodes(r, E.fromstring(old_bytes), roles, version)
            for tag in ['rPr','defRPr','endParaRPr']:
                for e in r.findall('.//a:'+tag,NS):
                    if 'sz' not in e.attrib:continue
                    size=int(e.get('sz'))
                    ancillary=name.startswith(('ppt/handoutMasters/','ppt/notesMasters/','ppt/notesSlides/'))
                    if ancillary:
                        ancillary_sizes.add(size/100)
                        if size%100:ancillary_fractional.append({'part':name,'size':size/100})
                    else:
                        sizes.add(size/100)
                        if name in slide_numbers or re.fullmatch(r'ppt/charts/chart\d+\.xml', name):
                            slide_font_sizes.add(size/100)
                            if size % 100:
                                location = {'slide': slide_numbers[name]} if name in slide_numbers else {}
                                finding = {'kind': 'fractional_point_size', 'part': name,
                                           'size': size/100, **location}
                                if e in protected:
                                    review_items.append({**finding, 'scope': 'protected_baseline'})
                                else:
                                    issues.append(finding)
                        elif name.startswith(('ppt/slideMasters/', 'ppt/slideLayouts/')):
                            template_font_sizes.add(size/100)
            if name not in slide_numbers:continue
            slide=slide_numbers[name]
            if delivery and strict and slide_contract.get('page_role') == 'body' and page_size is not None:
                from template_guard import interval, objects

                for node in objects(r):
                    identity = object_identity(node)
                    bounds = [interval(node, axis) for axis in ('x', 'y')]
                    if any(span is not None and
                           (span[0] < -3175 or span[1] > int(page_size.get('c' + axis)) + 3175)
                           for span, axis in zip(bounds, ('x', 'y'))):
                        review_items.append({'kind': 'object_bounds_review', 'slide': slide,
                                             'shape_id': identity.get('id'), 'name': identity.get('name')})
            for sp in r.findall('.//p:sp',NS):
                body=sp.find('p:txBody',NS)
                if body is None:continue
                text='\n'.join(''.join(t.text or '' for t in p.findall('.//a:t',NS)) for p in body.findall('a:p',NS))
                if not text.strip():continue
                cv=sp.find('p:nvSpPr/p:cNvSpPr',NS)
                is_textbox=cv is not None and cv.get('txBox') in ('1', 'true')
                bp=body.find('a:bodyPr',NS)
                if is_textbox:
                    # txBox identity alone does not prove that native defaults were preserved.
                    ext=sp.find('p:spPr/a:xfrm/a:ext',NS)
                    identity = object_identity(sp)
                    boxes.append({'slide':slide,'text':text,'height_emu':int(ext.get('cy')) if ext is not None else None,
                                  'shape_id':identity.get('id') if identity is not None else None,
                                  'name':identity.get('name') if identity is not None else None,
                                  'format':textbox_format(body)})
                    if sp not in protected and bp is not None and bp.find('a:spAutoFit',NS) is not None:
                        if bp.get('wrap')=='none':
                            issues.append({'kind':'autogrow_textbox_can_resize_width','slide':slide,'text':text})
                        # A height smaller than every normal-size run cannot hold even one line.
                        # Restrict this signal to horizontal, unrotated, explicitly sized text.
                        sizes_pt=[int(r.get('sz'))/100 for r in body.findall('a:p/a:r/a:rPr',NS)
                                  if r.get('sz') and r.get('baseline','0')=='0']
                        xf=sp.find('p:spPr/a:xfrm',NS)
                        if (ext is not None and xf.get('rot','0')=='0' and bp.get('vert','horz')=='horz'
                                and sizes_pt and int(ext.get('cy'))/12700 < min(sizes_pt)):
                            issues.append({'kind':'autogrow_textbox_height_below_font_size','slide':slide,'text':text})
                else:
                    identity=sp.find('p:nvSpPr/p:cNvPr',NS)
                    allowed=[i for i,item in enumerate(expected) if identity is not None and matches_label(item,slide,identity,text)]
                    if not allowed:
                        declaration = next((item for item in roles if identity is not None and
                                            (str(item.get('shape_id')) == identity.get('id') or
                                             item.get('name') == identity.get('name'))), None)
                        if declaration is not None:
                            # The versioned contract already checks role and text-container properties.
                            if declaration['role'] in SHAPE_LABEL_ROLES:
                                labels += 1
                            continue
                        if sp.find('p:nvSpPr/p:nvPr/p:ph', NS) is None:
                            review_items.append({
                                'kind': 'undeclared_shape_text', 'slide': slide, 'text': text,
                                'shape_id': identity.get('id') if identity is not None else None,
                                'name': identity.get('name') if identity is not None else None,
                            })
                        continue
                    used_labels.update(allowed);labels+=1
                    props=sp.find('p:spPr',NS)
                    border=props.find('a:ln',NS) if props is not None else None
                    if not (visible_paint(props) or (border is not None and border.get('w')!='0' and visible_paint(border))):
                        issues.append({'kind':'shape_label_has_no_encoded_visible_container','slide':slide,'text':text})
                    # Exceptions are per object; center is the default label alignment.
                    item=expected[allowed[0]];align=item.get('align','ctr');anchor=item.get('anchor','ctr')
                    if bp is None or bp.get('anchor')!=anchor:
                        issues.append({'kind':'shape_label_anchor_unverified','slide':slide,'text':text,'expected':anchor})
                    for para in body.findall('a:p',NS):
                        if not ''.join(t.text or '' for t in para.findall('.//a:t',NS)).strip():continue
                        pp=para.find('a:pPr',NS)
                        if pp is None or pp.get('algn')!=align:
                            issues.append({'kind':'shape_label_alignment_unverified','slide':slide,'text':text,'expected':align});break
            for table_number, tbl in enumerate(r.findall('.//a:tbl', NS), 1):
                tables+=1
                filled_headers = slide_contract.get('filled_header_tables', [])
                table_node = next((item for item in r.findall('.//p:graphicFrame', NS)
                                   if item.find('.//a:tbl', NS) is tbl), None)
                identity = object_identity(table_node) if table_node is not None else None
                table_role = next((item for item in roles if item['role'] == 'table' and identity is not None
                                   and (str(item.get('shape_id')) == identity.get('id')
                                        or item.get('name') == identity.get('name'))), {})
                allowed_fills = set(table_role.get('table_filled_rows', []))
                if table_number in filled_headers:
                    allowed_fills.add(1)
                table_issues = []
                for row_number, row in enumerate(tbl.findall('a:tr', NS), 1):
                    for cell in row.findall('a:tc', NS):
                        cells += 1
                        if row_number in allowed_fills:
                            continue
                        pr = cell.find('a:tcPr', NS)
                        if pr is None or pr.find('a:noFill',NS) is None or any(pr.find('a:'+t,NS) is not None for t in ['solidFill','gradFill','pattFill','blipFill']):
                            table_issues.append({'kind':'table_cell_has_fill','slide':slide,'table':table_number,'row':row_number})
                check_table_edges(tbl, slide, table_number, table_issues, review_items)
                if tbl in protected:
                    review_items.extend({**item, 'scope': 'protected_baseline'} for item in table_issues)
                else:
                    issues.extend(table_issues)
    if manifest:
        for i,box in enumerate(expected):
            if box.get('kind')=='shape_label':
                if i not in used_labels:issues.append({'kind':'missing_shape_label','slide':box['slide'],'text':box['text']})
                continue
            matches = [item for item in boxes if item['slide'] == box['slide'] and item['text'] == box['text']
                       and ('shape_id' not in box or item['shape_id'] == str(box['shape_id']))
                       and ('name' not in box or item['name'] == box['name'])]
            if len(matches) != 1:
                kind = 'missing_textbox' if not matches else 'ambiguous_textbox'
                issues.append({'kind':kind,'slide':box['slide'],'text':box['text']})
                continue
            actual = matches[0]
            compare_textbox_format(box, actual, issues)
            if 'h' in box and actual['height_emu']!=round(box['h']*9525):issues.append({'kind':'textbox_height_changed','slide':box['slide'],'text':box['text']})
            if 'lines' in box and len(actual['text'].split('\n'))!=box['lines']:issues.append({'kind':'authored_line_count_changed','slide':box['slide'],'text':box['text']})
    result = {
        'passed': not issues,
        'strict_delivery': strict,
        'issues': issues,
        'manual_review_items': review_items,
        'textbox_count': len(boxes),
        'shape_label_count': labels,
        'native_table_count': tables,
        'table_cell_count': cells,
        'font_sizes_pt': sorted(sizes),
        'odd_integer_sizes_pt': [s for s in sorted(sizes) if s % 2],
        'slide_chart_font_sizes_pt': sorted(slide_font_sizes),
        'master_layout_font_sizes_pt': sorted(template_font_sizes),
        'notes_handout_font_sizes_pt': sorted(ancillary_sizes),
        'notes_handout_fractional_fonts': ancillary_fractional,
        'scope': 'PPTX property checks only. Review document roles, inherited styles, wrapping, '
                 'optical alignment and edit behavior in the presentation application.',
    }

    if delivery:
        result['delivery_review_items'] = delivery_review_items
    if evidence_review:
        result['evidence_review'] = evidence_review
    if native_chart_data is not None:
        result['native_chart_data'] = native_chart_data
    if version == 1:
        result['compatibility_check'] = {
            'status': 'PASS' if result['passed'] else 'FAIL',
            'scope': 'LEGACY_OBJECT_ONLY' if revision else 'LEGACY_CONTRACT_V1',
        }
    return result

if __name__=='__main__':
    p = argparse.ArgumentParser()
    p.add_argument('pptx')
    p.add_argument('--manifest')
    p.add_argument('--output')
    p.add_argument('--delivery', action='store_true', help='Formal delivery: requires --contract unless using --legacy-scan')
    p.add_argument('--contract', help='Check project-specific slide and object expectations')
    p.add_argument('--strict-delivery', action='store_true', help='Require a versioned contract and enforce declared coverage')
    p.add_argument('--legacy-scan', action='store_true', help='Use the historical report-only delivery scan')
    p.add_argument('--legacy-contract', action='store_true', help='Read an archived version 1 contract in compatibility mode')
    p.add_argument('--baseline', help='Original PPTX matching the SHA-256 in a revision contract')
    p.add_argument('--work-file-only', action='store_true', help='Stop after the internal file check')
    p.add_argument('--recipient', help='Actual PPTX to release after work-file verification')
    p.add_argument('--release-plan', help='JSON projection for the independently saved recipient copy')
    p.add_argument('--release-approvals', help='JSON publication purposes keyed by scan finding ID')
    p.add_argument('--textbox-layout', help='Verify saved auto-grow heights against measured evidence')
    args = p.parse_args()
    if args.legacy_scan and (args.strict_delivery or args.baseline):
        p.error('--legacy-scan cannot be combined with strict delivery or a baseline')
    if args.legacy_contract and (not args.contract or args.legacy_scan):
        p.error('--legacy-contract requires a version 1 contract')
    if args.legacy_scan and args.contract:
        try:
            if 'schema_version' in json.loads(Path(args.contract).read_text(encoding='utf-8-sig')):
                p.error('--legacy-scan cannot be combined with a versioned contract')
        except (OSError, ValueError) as exc:
            p.error(str(exc))
    if args.work_file_only and args.recipient:
        p.error('--work-file-only cannot include a recipient')
    if (args.recipient or args.release_plan or args.release_approvals) and (
            not args.delivery or not args.recipient or args.legacy_scan or args.legacy_contract):
        p.error('Recipient verification requires --delivery --recipient and a current contract')
    inputs = (args.pptx, args.contract, args.manifest, args.baseline, args.textbox_layout,
              args.recipient, args.release_plan, args.release_approvals)
    if args.output and Path(args.output).resolve() in {Path(path).resolve() for path in inputs if path}:
        p.error('Output must not overwrite an input file')
    from hashlib import sha256
    work_fingerprint = sha256(Path(args.pptx).read_bytes()).hexdigest() if args.recipient and Path(args.pptx).is_file() else None
    try:
        result = check(args.pptx, args.manifest, args.delivery, args.contract,
                       args.strict_delivery or (args.delivery and not args.legacy_scan), args.baseline, args.legacy_contract)
        if args.textbox_layout:
            from textbox_geometry import verify
            geometry = verify(args.pptx, args.textbox_layout)
            evidence = json.loads(Path(args.textbox_layout).read_text(encoding='utf-8-sig'))
            contract = json.loads(Path(args.contract).read_text(encoding='utf-8-sig')) if args.contract else {}
            expected_scope = contract.get('slides') if contract.get('mode') == 'revision' else None
            if evidence.get('scope') != expected_scope:
                geometry['issues'].append({'kind': 'textbox_geometry_scope_mismatch'})
            result['textbox_layout'] = geometry
            result['issues'].extend(geometry['issues'])
            result['passed'] = result['passed'] and not geometry['issues']
    except (BadZipFile, OSError, KeyError, TypeError, ValueError, E.ParseError) as exc:
        result = {'passed': False, 'issues': [{'kind': 'unreadable_input', 'error': str(exc)}]}
    if args.delivery:
        from hashlib import sha256

        path = Path(args.pptx)
        try:
            digest = sha256(path.read_bytes()).hexdigest()
        except OSError:
            digest = None
        result['delivery_status'] = {
            'pptx_sha256': digest,
            'final_review': {'status':'NOT_VERIFIED','next':'仅文件层。按 tools.md 复核最终交付件、逐页实证与全场连读。'},
            'content_evidence': {'status': 'NOT_VERIFIED'},
            'file_properties': {'status': 'PASS' if result['passed'] else 'FAIL',
                                'scope': 'Declared objects and protected file properties'},
            'rendered_layout': {'status': 'NOT_VERIFIED'},
            'edit_behavior': {'status': 'NOT_VERIFIED'},
        }
        if compatibility := result.get('compatibility_check'):
            compatibility['status'] = 'PASS' if result['passed'] else 'FAIL'
            result['delivery_status']['file_properties'] = {
                'status': 'NOT_VERIFIED' if result['passed'] else 'FAIL',
                'scope': compatibility['scope'],
            }
        if 'native_chart_data' in result:
            result['delivery_status']['native_chart_data'] = result['native_chart_data']
        status = result['delivery_status']
        status['work_file_sha256'] = digest
        status['recipient_file'] = {'status': 'NOT_VERIFIED'}
        if args.recipient and result['passed']:
            from lxml.etree import XMLSyntaxError
            from recipient_delivery import inspect, verify_projection

            def load(path):
                return json.loads(Path(path).read_text('utf-8-sig')) if path else {}

            try:
                recipient = Path(args.recipient)
                projection = verify_projection(Path(args.pptx), recipient, load(args.release_plan))
                if projection['source_sha256'] != work_fingerprint:
                    raise ValueError('The work file changed during verification')
                scan = inspect(recipient, load(args.release_approvals))
                status['recipient_sha256'] = scan['pptx_sha256']
                if scan['pptx_sha256'] != projection['recipient_sha256']:
                    raise ValueError('The recipient changed during verification')
                status['recipient_file'] = {'status': ('FAIL' if projection['status'] == 'FAIL'
                                                       else scan['status']),
                                            'scope': 'Package review and authorized release projection',
                                            'inspection': scan, 'projection': projection}
            except (OSError, ValueError, TypeError, KeyError, BadZipFile, XMLSyntaxError) as exc:
                status['recipient_file'] = {'status': 'FAIL', 'error': str(exc)}
            result['passed'] = status['recipient_file']['status'] == 'PASS'
        if (result['passed'] and not args.recipient and not args.work_file_only
                and not (args.legacy_scan or args.legacy_contract)):
            contract_data = json.loads(Path(args.contract).read_text('utf-8-sig')) if args.contract else {}
            if contract_data.get('mode') != 'sample':
                result['passed'] = False
                result['issues'].append(dict(kind='missing_delivery_scope',
                    fix='仅核工作稿加 --work-file-only，核收件稿用 --recipient 收件稿.pptx，并按需提供发布计划和授权。'))
    text=json.dumps(result,ensure_ascii=False,indent=2)
    if args.output:Path(args.output).write_text(text,encoding='utf-8')
    print(text)
    pending = (args.delivery and result.get('delivery_status', {}).get('recipient_file', {}).get('status') == 'NOT_VERIFIED'
               and result['delivery_status']['file_properties']['status'] == 'PASS')
    raise SystemExit(0 if result['passed'] else 2 if pending else 1)
