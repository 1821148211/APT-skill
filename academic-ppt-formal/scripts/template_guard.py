"""Protect the preset cover and body header using the pinned template."""
import argparse
from delivery_preflight import is_template_heading
from copy import deepcopy
from hashlib import sha256
import json
import math
import os
import re
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from delivery_preflight import EMU_PER_PT, NS, family_name, native_title, object_identity, object_text, relationships
from delivery_preflight import presentation_slide_parts

ROOT = Path(__file__).resolve().parents[1]
PROFILE = json.loads((ROOT / 'references/rich_style_profile.json').read_text(encoding='utf-8'))
RULE = PROFILE['template_protection']
BLANK_TITLE = "空白起稿页面标题"
BLANK_DIVIDER = "空白起稿页首分隔线"
PRESENTATION = 'ppt/presentation.xml'
TREE = 'p:cSld/p:spTree'


def open_template(path):
    """Open an editable working copy. Convert the non-macro POTX content type only in memory."""
    from io import BytesIO
    from pptx import Presentation
    path=Path(path)
    if path.suffix.lower()=='.pptx':return Presentation(path)
    if path.suffix.lower()!='.potx':
        raise ValueError('仅支持未加密的 PPTX 或 POTX，其他格式须由原应用另存工作副本')
    data=BytesIO()
    with ZipFile(path) as src,ZipFile(data,'w',compression=8) as dst:
        for name in src.namelist():
            raw=src.read(name)
            if name=='[Content_Types].xml':
                root=ET.fromstring(raw)
                main=next((node for node in root if node.get('PartName')=='/ppt/presentation.xml'),None)
                value='application/vnd.openxmlformats-officedocument.presentationml.template.main+xml'
                if main is None or main.get('ContentType')!=value:
                    raise ValueError('核实 POTX 的主文档类型，勿直接改扩展名')
                main.set('ContentType',value.replace('.template.', '.presentation.'))
                raw=ET.tostring(root,encoding='utf-8',xml_declaration=True)
            dst.writestr(name,raw)
    data.seek(0)
    return Presentation(data)


def slide_outputs(path, data, plans):
    """Keep just the relationships needed for local proof, outside the deliverable."""
    keys = ('research','purposes','text_styles','table_marks','images','intent','focus_rows','diagram_symbols','drawings','callout_pairs','sentence_columns','section_frames','row_bounds','matched_columns','region_links','evidence_pairs','picture_columns', 'picture_rows', 'zoom_pairs', 'category_grids', 'auto_dividers')
    pages = {}
    for n,plan in plans.items():
        page={k:plan[k] for k in keys if plan.get(k)}
        if page.get('research',{}).get('required',{}).get('purposes'):
            page.pop('purposes',None)
        if page:pages[str(n)]=page
    files = []
    if pages:
        details = dict(sha256=sha256(data).hexdigest(), pages=pages)
        files.append((path.with_suffix('.layout.json'), json.dumps(details,ensure_ascii=False).encode('utf8')))
    files.append((path,data))
    return files


def save_template(deck, path, plans):
    """另存自带模板的 PPTX 与同名页纲，保留已有文件。"""
    from io import BytesIO
    from run import write_outputs
    path=Path(path)
    if path.suffix.lower()!='.pptx':
        raise ValueError('使用新的 .pptx 路径')
    path.parent.mkdir(parents=True,exist_ok=True)
    buf=BytesIO()
    deck.save(buf)
    write_outputs([(path.with_suffix('.plan.json'),json.dumps(plans,ensure_ascii=False,indent=2).encode('utf8')),
                   *slide_outputs(path,buf.getvalue(),plans)])


def template_differences(original,output,page_map):
    """Compare mapped layout/master/theme dependencies, independent of slide text."""
    from structural_revision import snapshot
    from recipient_delivery import files,relation_graph,part_types
    def examine(path,indices):
        with ZipFile(path) as z:
            names=presentation_slide_parts(z)
            parts=files(z)
        if any(not 1<=i<=len(names) for i in indices):
            raise ValueError('模板映射页号超出范围，按实际文件内实体页填写')
        size=ET.fromstring(parts[PRESENTATION]).find('p:sldSz',NS)
        chosen=[names[i-1] for i in indices]
        graph=relation_graph(parts)
        # Only traverse the layout branch. Avoid re-reading every slide and its notes.
        graph=dict(graph)
        for part in chosen:
            key,links=graph.get(part,('',[]))
            graph[part]=(key,[r for r in links if r.get('Type','').endswith('/slideLayout')])
        layouts=snapshot(parts,list(dict.fromkeys(chosen)),graph,part_types(parts))
        indexed=dict(zip(dict.fromkeys(chosen),layouts))
        return (size.get('cx'),size.get('cy')), [indexed[n]['layout'] for n in chosen]
    keys=list(page_map)
    a,orig=examine(original,[page_map[k] for k in keys])
    b,actual=examine(output,[int(k) for k in keys])
    if a!=b:yield dict(kind='template_size_changed',before=a,after=b)
    for k,expected,found in zip(keys,orig,actual):
        # A newly cloned slide may use a different relationship id for the same layout.
        if len(expected)!=1 or len(found)!=1 or expected[0][1:]!=found[0][1:]:
            yield dict(kind='template_layout_changed',slide=int(k),original_page=page_map[k])


def donor_path(role):
    variable = {'paper_opening': 'ACADEMIC_PPT_FORMAL_PAPER_TEMPLATE',
                'closing': 'ACADEMIC_PPT_FORMAL_BLUE_TEMPLATE'}.get(role, 'ACADEMIC_PPT_FORMAL_TEMPLATE')
    if configured_path := os.environ.get(variable):
        return Path(configured_path).expanduser()
    folder = Path(os.environ.get('ACADEMIC_PPT_FORMAL_ASSETS',
                  Path.home() / 'Desktop' / '汇报' / '模板')).expanduser()
    directory = folder if role == 'closing' else folder / '校验基准'
    expected = directory / RULE[role]['file']
    if not expected.exists() and directory.is_dir():
        # A legacy copy may have a localized prefix. Accept only the pinned bytes.
        suffix = RULE[role]['file'].removeprefix('配套')
        for candidate in directory.glob('*' + suffix):
            try:
                if candidate.is_file() and sha256(candidate.read_bytes()).hexdigest() == RULE[role]['sha256']:
                    return candidate
            except OSError:
                continue
    return expected


def donor(role):
    item = RULE[role]
    path = donor_path(role)
    if not path.is_file():
        raise ValueError(f'缺少配套模板原件 {path}。已指定模板时核对路径。无模板的新稿请显式使用 Talk(portable=True)。')
    if sha256(path.read_bytes()).hexdigest() != item['sha256']:
        raise ValueError('Trusted template source hash mismatch: ' + path.name)
    return ZipFile(path)


def _significant_text(node):
    value = node.text
    return value if value and (value.strip() or node.tag == DRAWING + 't') else ''


def _same_tree(left, right):
    """Compare signature semantics without materializing large logo trees."""
    # Child counts plus preorder preserve the entire ordered tree structure.
    for a, b in zip(left.iter(), right.iter(), strict=True):
        if (a.tag != b.tag or len(a) != len(b) or a.attrib != b.attrib
                or _significant_text(a) != _significant_text(b)):
            return False
    return True


def signature(node):
    if node is None:
        return None
    # ElementTree expands namespace prefixes. Ignore pretty-print indentation only.
    return (node.tag, sorted(node.attrib.items()), _significant_text(node),
            tuple(signature(child) for child in node))


RELATIONSHIPS_TAG = "{http://schemas.openxmlformats.org/package/2006/relationships}Relationships"
DRAWING = "{" + NS["a"] + "}"


def package_xml_signature(data):
    root = ET.fromstring(data)
    result = signature(root)
    if root.tag == RELATIONSHIPS_TAG:
        # Relationship references resolve by ID, independently of element order.
        return (*result[:3], tuple(sorted(result[3], key=repr)))
    return result


def header_signature(node):
    node = deepcopy(node)
    for font in node.findall("p:txBody/a:p/*/a:rPr/a:latin", NS) + node.findall(
            "p:txBody/a:p/a:endParaRPr/a:latin", NS):
        if font.attrib in ({"typeface": "Microsoft YaHei"}, {
            "typeface": "微软雅黑", "panose": "020B0503020204020204", "charset": "-122"
        }):
            font.attrib.clear()
            font.set("typeface", "Microsoft YaHei")
    for paragraph in node.findall("p:txBody/a:p", NS):
        if len(paragraph) < 2 or paragraph[-1].tag != DRAWING + "endParaRPr":
            continue
        run = paragraph[-2]
        props = run.find("a:rPr", NS) if run.tag == DRAWING + "r" else None
        if props is not None and signature(paragraph[-1])[1:] == signature(props)[1:]:
            paragraph.remove(paragraph[-1])
    return field_signature(node)


def field_signature(node):
    node = deepcopy(node)
    identity = object_identity(node)
    identity.attrib.pop('id', None)
    for para in node.findall('p:txBody/a:p', NS):
        last = None
        for child in list(para):
            if child.tag != '{%s}r' % NS['a']:
                last = None
                continue
            value = child.find('a:t', NS)
            if value is None:
                continue
            value.text = '*'
            current = signature(child)
            if current == last:
                para.remove(child)
            last = current
    return signature(node)


def cover_field_signature(node):
    # Refillable fields may use the current script-specific fonts. Preserve every other property.
    node = deepcopy(node)
    for props in node.findall('p:txBody/a:p/*/a:rPr', NS):
        for font in list(props):
            if font.tag in {DRAWING + name for name in ('latin', 'ea', 'cs')}:
                props.remove(font)
    return field_signature(node)


def blank_affiliation_signature(node):
    node = deepcopy(node)
    for paragraph in node.findall('p:txBody/a:p', NS):
        # Editors may drop the whole empty run and its unobservable paragraph styling.
        node.find('p:txBody', NS).remove(paragraph)
    return field_signature(node)


def cover_object_signature(original, current):
    name = object_identity(original).get('name')
    if name == RULE['cover']['roles']['affiliation'] and not object_text(current).strip():
        return blank_affiliation_signature(original) == blank_affiliation_signature(current)
    if name in RULE['cover']['fields']:
        return cover_field_signature(original) == cover_field_signature(current)
    return _same_tree(original, current)


def objects(root):
    return [n for n in root.find(TREE, NS) if object_identity(n) is not None]


def shell(root, allow_hidden=False):
    root = deepcopy(root)
    show = root.get("show")
    if show in ("1", "true") or (allow_hidden and show in ("0", "false")):
        root.attrib.pop("show")
    for node in objects(root):
        root.find(TREE, NS).remove(node)
    return signature(root)


def interval(node, axis="y"):
    """Projected interval of top-level OOXML bounds, including rotation and stroke."""
    xf = next((node.find(p, NS) for p in ('p:spPr/a:xfrm','p:grpSpPr/a:xfrm','p:xfrm')
               if node.find(p, NS) is not None), None)
    if xf is None:
        return None
    off, ext = xf.find('a:off', NS), xf.find('a:ext', NS)
    if off is None or ext is None:
        return None
    origin, w, h = int(off.get(axis)), int(ext.get('cx')), int(ext.get('cy'))
    angle = math.radians(int(xf.get('rot', 0))/60000)
    line = node.find('p:spPr/a:ln', NS)
    stroke = int(line.get('w', 0)) if line is not None else 0
    if node.tag == '{%s}grpSp' % NS['p']:
        start, size = xf.find('a:chOff',NS), xf.find('a:chExt',NS)
        if start is None or size is None:
            return None
        for child in node:
            if object_identity(child) is None:
                continue
            for dim in ('x','y'):
                low = int(start.get(dim))
                high = low + int(size.get('c'+dim))
                span = interval(child, dim)
                if not span or span[0]<low or span[1]>high:
                    return None
    primary, secondary = (w,h) if axis=='x' else (h,w)
    radius = (abs(primary*math.cos(angle))+abs(secondary*math.sin(angle))+stroke)/2
    return origin+primary/2-radius, origin+primary/2+radius


def content_type_map(package):
    entries = ET.fromstring(package.read('[Content_Types].xml'))
    return {e.get('PartName', e.get('Extension')): e.get('ContentType') for e in entries}


def matches_fingerprint(package, part, expected):
    if part not in package.namelist():
        return False
    data = package.read(part)
    if sha256(data).hexdigest() in expected:
        return True
    if not part.endswith(('.xml','.rels')):
        return False
    with donor('body') as trusted:
        if part not in trusted.namelist():
            return False
        original = trusted.read(part)
        return (sha256(original).hexdigest() in expected and
                package_xml_signature(data) == package_xml_signature(original))


def protect(package, parts, roles):
    def issue(kind, **where):
        return {'rule_id':'TPL-01', 'kind':kind, **where}

    with donor('cover') as cover, donor('body') as body:
        paths = set(package.namelist())
        if len(paths) != len(package.namelist()):
            yield issue('duplicate_package_member')
        if len(parts) != len(roles) or len(set(parts)) != len(parts):
            yield issue('ambiguous_slide_mapping')
        entry = [rel for rel in relationships(package,'').values() if rel[0]=='officeDocument']
        if entry != [('officeDocument', PRESENTATION, False)]:
            yield issue('unexpected_office_document_entry', actual=entry)
        src_types, dst_types = content_type_map(body), content_type_map(package)
        for path in (PRESENTATION,*parts):
            reference = PRESENTATION if path == PRESENTATION else presentation_slide_parts(body)[1]
            if dst_types.get('/'+path) != src_types.get('/'+reference):
                yield issue('changed_presentation_content_type',part=path)
        fixed_prefixes = ('ppt/slideLayouts/', 'ppt/slideMasters/', 'ppt/theme/')
        fixed_parts = {name for name in body.namelist()
                       if name.startswith(fixed_prefixes) and not name.endswith('/')}
        for owner in sorted(fixed_parts):
            if owner.endswith('.xml'):
                fixed_parts.update(target for _, target, external in relationships(body, owner).values()
                                   if not external and target.startswith('ppt/media/'))
        for name in sorted(fixed_parts):
            ext = name.rsplit('.',1)[-1]
            if src_types.get('/'+name,src_types.get(ext)) != dst_types.get('/'+name,dst_types.get(ext)):
                yield issue('changed_template_content_type',part=name)
            if name not in paths:
                yield issue('missing_template_part', part=name)
                continue
            expected, actual = body.read(name), package.read(name)
            if expected == actual:
                continue
            if name.endswith(('.xml','.rels')):
                if package_xml_signature(expected) == package_xml_signature(actual):
                    continue
            yield issue('changed_template_part', part=name)
        ref = ET.fromstring(body.read(PRESENTATION))
        out = ET.fromstring(package.read(PRESENTATION))
        for tag in ('sldSz','sldMasterIdLst','defaultTextStyle'):
            if signature(ref.find('p:'+tag,NS)) != signature(out.find('p:'+tag,NS)):
                yield issue('changed_presentation_'+tag)
        for key,value in relationships(body,PRESENTATION).items():
            if value[0]=='slideMaster' and relationships(package,PRESENTATION).get(key)!=value:
                yield issue('changed_master_relationship',relationship=key)
        for index, (part,role) in enumerate(zip(parts, roles),1):
            if role == 'closing':
                with donor('closing') as reference:
                    expected = presentation_slide_parts(reference)[-1]
                    old, new = [ET.fromstring(z.read(p)) for z, p in ((reference, expected), (package, part))]
                    # Permit one internal speaker-notes part with a backlink to this slide.
                    links=list(relationships(package, part).values())
                    notes=[v for v in links if v[0]=='notesSlide']
                    if len(notes)==1:
                        _,target,external=notes[0]
                        if (not external and re.fullmatch(r'ppt/notesSlides/notesSlide[0-9]+[.]xml',target)
                                and target in package.namelist()
                                and ('slide',part,False) in relationships(package,target).values()):
                            links.remove(notes[0])
                    if (signature(old) != signature(new)
                            or sorted(relationships(reference, expected).values()) != sorted(links)):
                        yield issue('changed_native_closing_slide', slide=index)
                continue
            src = cover if role == 'cover' else body
            orig_part = presentation_slide_parts(src)[0 if role=='cover' else 1]
            old, new = (ET.fromstring(z.read(p)) for z,p in ((src,orig_part),(package,part)))
            layout = [v for v in relationships(src,orig_part).values() if v[0]=='slideLayout']
            target = [v for v in relationships(package,part).values() if v[0]=='slideLayout']
            allow_hidden = role in {"body", "section"}
            if target != layout or shell(old, allow_hidden) != shell(new, allow_hidden):
                yield issue('fixed_slide_properties_or_layout',slide=index)
            before, after = objects(old), objects(new)
            if role=='cover':
                if len(before)!=len(after):
                    yield issue('cover_inventory',slide=index)
                for a,b in zip(before,after):
                    if not cover_object_signature(a, b):
                        yield issue('cover_field_or_decoration',slide=index,name=object_identity(a).get('name'))
                continue
            layout_xml = ET.fromstring(body.read(layout[0][1]))
            header = next(n for n in before if native_title(n,layout_xml))
            if not after or header_signature(after[0]) != header_signature(header):
                yield issue('original_header_or_order',slide=index)
            # The fixed layout drawings define the occupied top band.
            band = max(y[1] for n in objects(layout_xml) if (y:=interval(n)) is not None)
            for n in after[1:]:
                bounds = interval(n)
                if native_title(n,layout_xml) or bounds is None or bounds[0]<=band and bounds[1]>=0:
                    yield issue('header_band_overlap_or_unmeasured',slide=index,name=object_identity(n).get('name'))


PACKAGE_METADATA = {
    "docProps/app.xml": {
        "{http://schemas.openxmlformats.org/officeDocument/2006/extended-properties}HeadingPairs",
        "{http://schemas.openxmlformats.org/officeDocument/2006/extended-properties}TitlesOfParts",
    },
    "docProps/core.xml": {
        "{http://purl.org/dc/terms/}modified",
        "{http://schemas.openxmlformats.org/package/2006/metadata/core-properties}revision",
    },
    "docProps/custom.xml": set(),
}
CUSTOM_PROPERTY = "{http://schemas.openxmlformats.org/officeDocument/2006/custom-properties}property"
PROPERTY_STRING = "{http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes}lpwstr"


def same_package_metadata(part, before, after):
    """Allow only the save statistics observed in ordinary presentation round-trips."""
    if part not in PACKAGE_METADATA:
        return False

    def normalized(data):
        root = ET.fromstring(data)
        for item in root:
            if item.tag in PACKAGE_METADATA[part]:
                item.text = None
                item[:] = []
            elif (part == "docProps/custom.xml" and item.tag == CUSTOM_PROPERTY
                    and item.get("name") == "ICV"
                    and item.get("fmtid") == "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}"
                    and len(item) == 1 and item[0].tag == PROPERTY_STRING and not len(item[0])
                    and re.fullmatch(r"[0-9A-F]{32}_[0-9]+", item[0].text or "")):
                item[0].text = None
        return signature(root)

    return normalized(before) == normalized(after)


def matches_revision_body_layout(package, part):
    """Use known layout content before applying the preset header band."""
    candidate = package_xml_signature(package.read(part))
    if not donor_path('body').is_file():
        return sha256(repr(candidate).encode('utf-8')).hexdigest() == RULE['body']['layout_signature_sha256']
    with donor('body') as trusted:
        page = presentation_slide_parts(trusted)[1]
        layout = next(path for kind, path, external in relationships(trusted, page).values()
                      if kind == 'slideLayout' and not external)
        return candidate == package_xml_signature(trusted.read(layout))


def protect_revision(baseline, package, parts, touched):
    """Preserve the selected revision source, including pre-existing header variants."""
    master_media = set()
    for name in baseline.namelist():
        if name.endswith('.xml') and name.startswith(('ppt/slideMasters/','ppt/slideLayouts/','ppt/theme/')):
            master_media.update(path for _,path,external in relationships(baseline,name).values()
                                if not external and path.startswith('ppt/media/'))
    for name in master_media:
        if name not in package.namelist() or baseline.read(name)!=package.read(name):
            yield {'kind':'revision_fixed_media', 'part':name}
    cover_fields = set(RULE['cover']['fields'])
    cover_names = None
    for page in touched:
        part=parts[int(page)-1]
        old,new=(ET.fromstring(z.read(part)) for z in (baseline,package))
        old_layout=[v for v in relationships(baseline,part).values() if v[0]=='slideLayout']
        new_layout=[v for v in relationships(package,part).values() if v[0]=='slideLayout']
        if old_layout!=new_layout or len(old_layout)!=1:
            yield {'kind':'revision_fixed_layout','slide':int(page)}
            continue
        layout=ET.fromstring(baseline.read(old_layout[0][1]))
        before,after=objects(old),objects(new)
        names = {object_identity(n).get('name') for n in before}
        is_cover = False
        if cover_fields <= names:
            if cover_names is None and donor_path('cover').is_file():
                with donor('cover') as src:
                    cover = ET.fromstring(src.read(presentation_slide_parts(src)[0]))
                    cover_names = {object_identity(n).get('name') for n in objects(cover)}
            # With no donor, the signed revision baseline is the source of the fixed artwork.
            is_cover = cover_names is None or cover_names <= names
        if is_cover:
            if len(before)!=len(after):
                yield {'kind':'revision_cover_inventory','slide':int(page)}
            for original,current in zip(before,after):
                if not cover_object_signature(original, current):
                    yield {'kind':'revision_cover_changed','slide':int(page),'name':object_identity(original).get('name')}
            continue
        headers=[(i,n) for i,n in enumerate(before) if native_title(n,layout) or
                 (is_template_heading(object_identity(n).get('name')) or object_identity(n).get('name') == BLANK_TITLE)]
        for i,header in headers:
            if i>=len(after) or header_signature(header) != header_signature(after[i]):
                yield {'kind':'revision_fixed_header','slide':int(page)}
        blank_line = next((n for n in before if object_identity(n).get('name') == BLANK_DIVIDER), None)
        if blank_line is not None:
            line_id = object_identity(blank_line).get('id')
            current = next((n for n in after if object_identity(n).get('id') == line_id), None)
            if signature(blank_line) != signature(current):
                yield {'kind': 'revision_fixed_header_divider', 'slide': int(page), 'shape_id': line_id}
        if headers:
            bounds=[interval(n) for n in objects(layout) if not native_title(n,layout)]
            # Only the known preset layout has its complete fixed artwork in the top band.
            fixed_header = any(is_template_heading(object_identity(n).get('name')) for _, n in headers)
            fixed_layout = (old_layout[0][1] == 'ppt/slideLayouts/slideLayout8.xml'
                          and (fixed_header or matches_revision_body_layout(baseline, old_layout[0][1])))
            if blank_line is not None:
                bounds = [interval(blank_line)]
            if (fixed_layout or blank_line is not None) and any(bounds):
                top=max(b[1] for b in bounds if b)
                known={object_identity(n).get('id'):signature(n) for n in before}
                for i,n in enumerate(after):
                    if any(i==k for k,_ in headers) or known.get(object_identity(n).get('id'))==signature(n):
                        continue
                    box=interval(n)
                    if native_title(n,layout) or box is None or box[0]<=top and box[1]>=0:
                        yield {'kind':'revision_changed_object_over_header','slide':int(page),'name':object_identity(n).get('name')}


def start(path):
    """Create a new deck using the pinned, sanitized original cover and native header."""
    from recipient_delivery import cleaned_parts, files, remove_parts, write_copy, xml, serialize

    with donor('cover') as cover, donor('body') as body:
        pages = presentation_slide_parts(body)
        part = pages[1]
        root = xml(body.read(part))
        for node in objects(root)[1:]:
            root.find(TREE,NS).remove(node)
        changes = {presentation_slide_parts(body)[0]:cover.read(presentation_slide_parts(cover)[0]),
                   part:serialize(root)}
        package = files(body)
        package.update(changes)
        if len(pages) > 2:
            presentation = xml(package[PRESENTATION])
            slide_ids = presentation.find("p:sldIdLst", NS)
            for node in list(slide_ids)[2:]:
                slide_ids.remove(node)
            package[PRESENTATION] = serialize(presentation)
            remove_parts(package, set(pages[2:]))
        write_copy(path, cleaned_parts(package, pages[:2], {"prune_orphans": True}))


def start_blank(path):
    """Create the anonymous reference header from the shared point geometry."""
    try:
        from pptx import Presentation
        from pptx.dml.color import RGBColor
        from pptx.enum.shapes import MSO_CONNECTOR
        from pptx.enum.text import MSO_AUTO_SIZE, PP_ALIGN
        from pptx.oxml.xmlchemy import OxmlElement
        from pptx.util import Emu, Pt
    except ImportError as exc:
        raise ValueError("Install python-pptx to create an editable blank starter.") from exc

    spec = PROFILE["blank_header"]
    deck = Presentation()
    deck.slide_width, deck.slide_height = map(Pt, spec["slide_pt"])
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    header = slide.shapes.add_textbox(*map(Emu, spec["title_box_emu"]))
    header.name = BLANK_TITLE
    frame = header.text_frame
    frame.auto_size = MSO_AUTO_SIZE.NONE
    frame.margin_left = frame.margin_right = Pt(7.2)
    frame.margin_top, frame.margin_bottom = Pt(spec["title_top_inset_pt"]), Pt(3.6)
    para = frame.paragraphs[0]
    para.alignment = PP_ALIGN.LEFT
    para.line_spacing = 1.0
    run = para.add_run()
    run.text = "页面标题"
    run.font.name = PROFILE['font']['latin']
    run.font.size = Pt(spec["title_pt"])
    run.font.bold = True
    run.font.color.rgb = RGBColor.from_string("000000")
    props = run._r.get_or_add_rPr()
    props.set("spc", str(round(spec["title_spacing_pt"] * 100)))
    east_asian = OxmlElement("a:ea")
    east_asian.set("typeface", spec["title_font"])
    props.append(east_asian)
    complex_font = OxmlElement('a:cs')
    complex_font.set('typeface', PROFILE['font']['cs'])
    props.append(complex_font)
    x, y, width = spec["divider_emu"]
    line = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Emu(x), Emu(y), Emu(x + width), Emu(y))
    line.name = BLANK_DIVIDER
    for effect in line._element.xpath(".//a:effectRef"):
        effect.set("idx", "0")
    line.line.width = Pt(spec["divider_width_pt"])
    line.line.color.rgb = RGBColor.from_string(spec["divider_rgb"])
    from io import BytesIO
    from recipient_delivery import cleaned_parts, files, write_copy

    generated = BytesIO()
    deck.save(generated)
    with ZipFile(generated) as package:
        parts = cleaned_parts(files(package), presentation_slide_parts(package), {"prune_orphans": True})
    write_copy(path, parts)


def protect_new(package, parts, contract):
    roles=[contract['slides'][str(i)]['page_role'] for i in range(1,len(parts)+1)]
    if contract['template'].get('family')!='portable':
        yield from protect(package,parts,roles)
        return
    offset=int(contract['mode']=='full')
    yield from check_blank(package,parts[offset:],offset)
    for n,part in enumerate(parts,1):
        root=ET.fromstring(package.read(part))
        if root.get('show') in ('0','false'):
            yield dict(kind='portable_hidden_slide',slide=n)
        if n>offset:
            continue
        expected={o['role'] for o in contract['slides'][str(n)]['objects']}
        if {object_identity(a).get('name') for a in objects(root)}!={'portable_'+k for k in expected}:
            yield dict(kind='portable_cover_fields',slide=n)


def check_blank(package, parts, offset=0):
    spec = PROFILE["blank_header"]
    size = ET.fromstring(package.read(PRESENTATION)).find("p:sldSz", NS)
    if size is None or any(int(size.get(k)) != round(pt * EMU_PER_PT)
                           for k, pt in zip(("cx", "cy"), spec["slide_pt"])):
        yield {"kind": "blank_reference_page_size"}
    x, y, width = spec["divider_emu"]
    fixed = {BLANK_TITLE: spec["title_box_emu"], BLANK_DIVIDER: (x, y, width, 0)}
    for page, part in enumerate(parts, 1+offset):
        nodes = objects(ET.fromstring(package.read(part)))
        for name, frame in fixed.items():
            matches = [node for node in nodes if object_identity(node).get("name") == name]
            if len(matches) != 1:
                yield {"kind": "blank_reference_object_count", "slide": page, "name": name}
                continue
            node = matches[0]
            xf = node.find("p:spPr/a:xfrm", NS)
            if xf is None or int(xf.get("rot", 0)) % 21600000 or any(
                    xf.get(key) in {"true", "1"} for key in ("flipH", "flipV")):
                yield {"kind": "blank_reference_transform", "slide": page, "name": name}
                continue
            off, ext = xf.find("a:off", NS), xf.find("a:ext", NS)
            if off is None or ext is None or any(
                    abs(int(item.get(key)) - expected) > 1
                    for (item, key), expected in zip(((off, "x"), (off, "y"), (ext, "cx"), (ext, "cy")), frame)):
                yield {"kind": "blank_reference_geometry", "slide": page, "name": name}
            if name == BLANK_DIVIDER:
                line = node.find("p:spPr/a:ln", NS)
                color = node.find("p:spPr/a:ln/a:solidFill/a:srgbClr", NS)
                shape = node.find("p:spPr/a:prstGeom", NS)
                if (node.tag != "{%s}cxnSp" % NS["p"] or shape is None or shape.get("prst") != "line"
                        or line is None or int(line.get("w", 0)) != round(spec["divider_width_pt"] * EMU_PER_PT)
                        or color is None or color.get("val", "").upper() != spec["divider_rgb"]):
                    yield {"kind": "blank_reference_divider_style", "slide": page, "name": name}
                continue
            body = node.find("p:txBody", NS)
            body_pr = body.find("a:bodyPr", NS) if body is not None else None
            if (body_pr is None or body_pr.find("a:noAutofit", NS) is None
                    or body_pr.get("tIns") != str(round(spec["title_top_inset_pt"] * EMU_PER_PT))):
                yield {"kind": "blank_reference_title_style", "slide": page, "name": name}
                continue
            props = [p.find("a:rPr", NS) for p in body.findall("a:p/a:r", NS)
                     if (p.findtext("a:t", "", NS)).strip()]
            if not props or any(
                    p is None or p.get("sz") != str(round(spec["title_pt"] * 100))
                    or p.get("b") not in {"1", "true"}
                    or any(p.find('a:' + script, NS) is None
                           or family_name(p.find('a:' + script, NS).get('typeface')) != family_name(face)
                           for script, face in PROFILE['font'].items())
                    or p.find("a:solidFill/a:srgbClr", NS) is None
                    or p.find("a:solidFill/a:srgbClr", NS).get("val") != "000000"
                    for p in props):
                yield {"kind": "blank_reference_title_style", "slide": page, "name": name}


if __name__=='__main__':
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('action', choices=('start','check'))
    p.add_argument('pptx',type=Path)
    modes = p.add_mutually_exclusive_group()
    modes.add_argument('--blank', action='store_true', help='Use the anonymous editable 960 x 540 pt reference header')
    modes.add_argument('--body-only', action='store_true', help='Check a body-only excerpt without a cover')
    modes.add_argument('--paper', action='store_true', help='Start from the fixed native paper-opening template')
    args=p.parse_args()
    if (args.paper and args.action != 'start') or (args.body_only and args.action != 'check'):
        p.error('--paper is for start and --body-only is for check')
    try:
        if args.action=='start':
            if args.paper:
                with donor('paper_opening'):
                    with args.pptx.open('xb') as dst:
                        dst.write(donor_path('paper_opening').read_bytes())
            else:
                (start_blank if args.blank else start)(args.pptx)
        else:
            with ZipFile(args.pptx) as z:
                parts=presentation_slide_parts(z)
                roles=['body']*len(parts)
                if parts and not args.body_only:
                    roles[0]='cover'
                if len(parts) > 1 and not args.blank:
                    tail = ET.fromstring(z.read(parts[-1]))
                    declared_names = {object_identity(n).get('name') for n in objects(tail)}
                    if declared_names == set(RULE['closing']['objects']):
                        roles[-1] = 'closing'
                if not parts:
                    errors = [{'kind':'empty_presentation'}]
                else:
                    errors = list(check_blank(z, parts) if args.blank else protect(z, parts, roles))
            scope = 'Blank reference header' if args.blank else 'preset fixed template only'
            result = {'scope': scope, 'sha256': sha256(args.pptx.read_bytes()).hexdigest(), 'issues': errors}
            if args.blank and not errors:
                spec = PROFILE['blank_header']
                result['heading_top_pt'] = round(spec['divider_emu'][1] / EMU_PER_PT
                                                 + spec['divider_width_pt'] / 2
                                                 + PROFILE['blue_body']['heading_gap_pt'], 4)
            print(json.dumps(result, ensure_ascii=False))
            raise SystemExit(bool(errors))

    except (ValueError, OSError) as error:
        p.error(str(error))
