"""Check active PPTX package parts and a project-specific slide contract."""
import posixpath
from urllib.parse import unquote
from xml.etree import ElementTree as ET
from zipfile import BadZipFile


NS = {
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
}
REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
EMU_PER_PT = 12700
SHAPES = {'sp', 'pic', 'cxnSp', 'graphicFrame', 'contentPart'}
TITLE_TYPES = {'title', 'ctrTitle'}
FONT_FAMILY_NAMES = {'微软雅黑': 'microsoft yahei', 'microsoft yahei': 'microsoft yahei'}


def relationships(package, part):
    parent, name = posixpath.split(part)
    rel_path = posixpath.join(parent, '_rels', name + '.rels')
    try:
        root = ET.fromstring(package.read(rel_path))
    except KeyError:
        return {}
    result = {}
    for rel in root.findall(f'{{{REL_NS}}}Relationship'):
        target = rel.get('Target', '')
        external = rel.get('TargetMode') == 'External'
        if not external and target:
            target = unquote(target.split('#', 1)[0])
            target = (target.lstrip('/') if target.startswith('/') else
                      posixpath.normpath(posixpath.join(parent, target)))
        result[rel.get('Id')] = (rel.get('Type', '').rsplit('/', 1)[-1], target, external)
    return result


def drawing_objects(root):
    tree = root.find('p:cSld/p:spTree', NS)
    if tree is None:
        return []
    return [node for node in tree.iter() if node.tag.rsplit('}', 1)[-1] in SHAPES]


def object_identity(node):
    for child in node:
        identity = child.find('p:cNvPr', NS)
        if identity is not None:
            return identity
    return None


def object_text(node):
    return '\n'.join(''.join(t.text or '' for t in para.findall('.//a:t', NS))
                     for para in node.findall('p:txBody/a:p', NS))


def native_title(node, layout):
    placeholder = node.find('p:nvSpPr/p:nvPr/p:ph', NS)
    if placeholder is None:
        return False
    if placeholder.get('type') in TITLE_TYPES:
        return True
    if placeholder.get('type') is not None or layout is None:
        return False
    idx = placeholder.get('idx', '0')
    return any(p.get('idx', '0') == idx and p.get('type') in TITLE_TYPES
               for p in layout.findall('.//p:ph', NS))


def object_kind(node, layout):
    if native_title(node, layout):
        return 'native_title'
    tag = node.tag.rsplit('}', 1)[-1]
    if tag == 'cxnSp':
        return 'line'
    if tag == 'sp':
        geom = node.find('p:spPr/a:prstGeom', NS)
        if geom is not None and geom.get('prst') == 'line':
            return 'line'
        if geom is not None and geom.get('prst') == 'rect' and node.find('p:spPr/a:noFill', NS) is not None:
            return 'outline'
    return tag


def explicit_text_style(node):
    for paragraph in node.findall('p:txBody/a:p', NS):
        default = paragraph.find('a:pPr/a:defRPr', NS)
        for run in paragraph:
            value = run.find('a:t', NS)
            if value is None or not (value.text or '').strip():
                continue
            props = run.find('a:rPr', NS)
            size = next((prop.get('sz') for prop in (props, default)
                         if prop is not None and prop.get('sz') is not None), None)
            faces = {}
            for script in ('latin', 'ea', 'cs'):
                for prop in (props, default):
                    face = prop.find(f'a:{script}', NS) if prop is not None else None
                    if face is not None:
                        faces[script] = face.get('typeface', '')
                        break
            yield float(size) / 100 if size is not None else None, faces


def explicit_text_colors(node):
    fills = {'solidFill', 'noFill', 'gradFill', 'pattFill', 'blipFill', 'grpFill'}
    for paragraph in node.findall('p:txBody/a:p', NS):
        default = paragraph.find('a:pPr/a:defRPr', NS)
        for run in paragraph:
            value = run.find('a:t', NS)
            if value is None or not (value.text or '').strip():
                continue
            fill = next((child for props in (run.find('a:rPr', NS), default) if props is not None
                         for child in props if child.tag.rsplit('}', 1)[-1] in fills), None)
            rgb = fill.find('a:srgbClr', NS) if fill is not None else None
            if rgb is None or len(rgb) or not rgb.get('val'):
                yield None
            else:
                yield rgb.get('val').upper()


def family_name(face):
    if face is None:
        return None
    normalized = face.strip().casefold()
    return FONT_FAMILY_NAMES.get(normalized, normalized)


def inspect_object(spec, node, layout, loc):
    if 'kind' in spec and object_kind(node, layout) != spec['kind']:
        yield {'kind': 'role_object_kind', 'expected': spec['kind'],
               'actual': object_kind(node, layout), **loc}
    if 'text' in spec and object_text(node) != spec['text']:
        yield {'kind': 'role_text', 'expected': spec['text'], 'actual': object_text(node), **loc}
    if 'line_pt' in spec:
        line = node.find('p:spPr/a:ln', NS)
        width = line.get('w') if line is not None else None
        actual = float(width) / EMU_PER_PT if width else None
        if actual != spec['line_pt']:
            yield {'kind': 'role_line_width', 'expected': spec['line_pt'], 'actual': actual, **loc}
    if 'font_pt' in spec or 'font' in spec:
        runs = list(explicit_text_style(node))
        if 'font_pt' in spec:
            expectation = spec['font_pt']
            allowed = set(expectation if isinstance(expectation, list) else [expectation])
            actual = {size for size, _ in runs}
            if actual != allowed:
                yield {'kind': 'role_point_size', 'expected': sorted(allowed),
                       'actual': sorted(actual, key=lambda val: -1 if val is None else val), **loc}
        if 'font' in spec:
            allowed = spec['font']
            if isinstance(allowed, str):
                allowed = {script: allowed for script in ('latin', 'ea', 'cs')}
            invalid = [{script: faces.get(script) for script in allowed} for _, faces in runs
                       if any(family_name(faces.get(script)) != family_name(face) for script, face in allowed.items())]
            if invalid or not runs:
                yield {'kind': 'role_font_face', 'expected': allowed, 'actual': invalid, **loc}
    if 'text_rgb' in spec:
        actual = set(explicit_text_colors(node))
        values = spec['text_rgb'] if isinstance(spec['text_rgb'], list) else [spec['text_rgb']]
        expected = {value.removeprefix('#').upper() for value in values}
        if actual != expected:
            yield {'kind': 'role_text_color', 'expected': sorted(expected),
                   'actual': sorted(actual, key=str), **loc}
    if 'line_spacing' in spec:
        actual = []
        for paragraph in node.findall('p:txBody/a:p', NS):
            if not any((t.text or '').strip() for t in paragraph.findall('.//a:t', NS)):
                continue
            spacing = paragraph.find('a:pPr/a:lnSpc/a:spcPct', NS)
            actual.append(float(spacing.get('val')) / 100000 if spacing is not None else None)
        expected = spec['line_spacing']
        if not actual or any(value != expected for value in actual):
            yield {'kind': 'role_line_spacing', 'expected': expected, 'actual': actual, **loc}
    if 'height_pt' in spec:
        extent = node.find('p:spPr/a:xfrm/a:ext', NS)
        actual = float(extent.get('cy')) / EMU_PER_PT if extent is not None else None
        expected = spec['height_pt']
        if actual is None or abs(actual - expected) > .25:
            yield {'kind': 'role_height', 'expected': expected, 'actual': actual, **loc}
    if 'position_pt' in spec:
        xfrm = node.find('p:spPr/a:xfrm', NS)
        for key, value in spec['position_pt'].items():
            off = xfrm.find('a:off', NS) if xfrm is not None else None
            actual = float(off.get(key)) / EMU_PER_PT if off is not None else None
            if actual is None or abs(actual - value) > spec.get('position_tolerance_pt', 0.25):
                yield {'kind': 'role_position', 'coordinate': key, 'expected': value,
                       'actual': actual, **loc}
    if 'bullet' in spec:
        bullets = [b.get('char') for b in node.findall('p:txBody/a:p/a:pPr/a:buChar', NS)]
        if bullets != [spec['bullet']]:
            yield {'kind': 'role_native_bullet', 'expected': spec['bullet'], 'actual': bullets, **loc}
    if 'bullet_font' in spec:
        faces = [b.get('typeface') for b in node.findall('p:txBody/a:p/a:pPr/a:buFont', NS)]
        if faces != [spec['bullet_font']]:
            yield {'kind': 'role_bullet_font', 'expected': spec['bullet_font'], 'actual': faces, **loc}


def inspect_slide_contract(spec, root, layout, number):
    objects = drawing_objects(root)
    loc = {'slide': number}
    required_count = spec.get('min_objects', 1)
    visible = [node for node in objects if (object_identity(node) is None or
               object_identity(node).get('hidden') not in {'1', 'true'})]
    if len(visible) < required_count:
        yield {'kind': 'slide_missing_objects', 'minimum': required_count,
               'actual': len(visible), **loc}
    if spec.get('native_title') and not any(native_title(n, layout) and object_text(n).strip() for n in visible):
        yield {'kind': 'slide_missing_native_title', **loc}
    if 'layout_name' in spec:
        node = layout.find('p:cSld', NS) if layout is not None else None
        actual = node.get('name') if node is not None else None
        if actual != spec['layout_name']:
            yield {'kind': 'unexpected_layout', 'expected': spec['layout_name'], 'actual': actual, **loc}
    if 'must_contain' in spec:
        text = '\n'.join(object_text(n) for n in visible)
        for required in spec['must_contain']:
            if required not in text:
                yield {'kind': 'expected_slide_text_missing', 'expected': required, **loc}
    for role in spec.get('objects', []):
        role_loc = {**loc, 'role': role['role']}
        key = 'shape_id' if 'shape_id' in role else 'name'
        attr = 'id' if key == 'shape_id' else 'name'
        matches = [node for node in visible if object_identity(node) is not None and
                   object_identity(node).get(attr) == str(role[key])]
        if len(matches) != 1:
            yield {'kind': 'role_identity_not_unique', 'identity': role[key],
                   'matches': len(matches), **role_loc}
            continue
        yield from inspect_object(role, matches[0], layout, role_loc)


def preflight(package, slide_parts, contract=None):
    contract = contract or {}
    names = set(package.namelist())
    issues = []
    layouts = {}
    parts_seen = set()

    def read_target(source, target):
        if target not in names:
            issues.append({'kind': 'missing_relationship_target', 'part': source, 'target': target})
            return None
        try:
            data = package.read(target)
        except (BadZipFile, OSError, ValueError) as exc:
            issues.append({'kind': 'unreadable_package_part', 'part': target, 'error': str(exc)})
            return None
        if not data:
            issues.append({'kind': 'empty_package_part', 'part': target, 'referenced_by': source})
            return None
        return data

    def walk(part):
        if part in parts_seen or part not in names:
            return
        parts_seen.add(part)
        for kind, target, external in relationships(package, part).values():
            if external or (kind == 'slide' and target not in slide_parts):
                continue
            if read_target(part, target) is not None and target.endswith('.xml'):
                walk(target)

    if not slide_parts:
        issues.append({'kind': 'no_active_slides'})
    if len(set(slide_parts)) != len(slide_parts):
        issues.append({'kind': 'duplicate_active_slide_part'})
    if 'slide_count' in contract and len(slide_parts) != contract['slide_count']:
        issues.append({'kind': 'unexpected_slide_count', 'expected': contract['slide_count'],
                       'actual': len(slide_parts)})

    walk('ppt/presentation.xml')
    for number, part in enumerate(slide_parts, 1):
        data = read_target('ppt/presentation.xml', part)
        if data is None:
            continue
        root = ET.fromstring(data)
        rels = relationships(package, part)
        layout_paths = [target for kind, target, external in rels.values()
                        if kind == 'slideLayout' and not external]
        layout = None
        if len(layout_paths) != 1 or layout_paths[0] not in names:
            issues.append({'kind': 'slide_without_layout', 'slide': number, 'part': part})
        else:
            layout_part = layout_paths[0]
            if layout_part not in layouts:
                layout_data = read_target(part, layout_part)
                layouts[layout_part] = ET.fromstring(layout_data) if layout_data is not None else None
                master_paths = [target for kind, target, external in relationships(package, layout_part).values()
                                if kind == 'slideMaster' and not external]
                if len(master_paths) != 1 or master_paths[0] not in names:
                    issues.append({'kind': 'layout_without_master', 'slide': number, 'part': layout_part})
            layout = layouts[layout_part]
        for node in root.iter():
            for attr, value in node.attrib.items():
                if attr.startswith('{' + NS['r'] + '}') and value and value not in rels:
                    issues.append({'kind': 'missing_slide_relationship', 'slide': number,
                                   'relationship_id': value})
        spec = {**contract.get('defaults', {}), **contract.get('slides', {}).get(str(number), {})}
        issues.extend(inspect_slide_contract(spec, root, layout, number))
    return issues


def is_template_heading(name):
    """Accept the current title marker and the exact legacy object identifier."""
    from hashlib import sha256
    return name == "配套模板标题" or sha256((name or "").encode("utf-8")).hexdigest() == "c582553241dd3bf9b7e0d5068eabb853f9190d32111da2bf8930606950a309bc"


def presentation_slide_parts(package):
    """Resolve slide parts in presentation order, excluding unused template pages."""
    document_relationship_namespace = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    presentation = ET.fromstring(package.read('ppt/presentation.xml'))
    targets = relationships(package, 'ppt/presentation.xml')
    parts = []
    for slide in presentation.findall('p:sldIdLst/p:sldId', NS):
        rel_id = slide.get(f'{{{document_relationship_namespace}}}id')
        kind, target, external = targets.get(rel_id, ('', '', False))
        if kind != 'slide' or external or not target:
            raise ValueError(f'Invalid presentation slide relationship: {rel_id}')
        parts.append(target)
    return parts

