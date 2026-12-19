"""Inspect the recipient's actual PPTX, or produce and verify a scoped release copy."""
import argparse
from delivery_preflight import is_template_heading
from collections import Counter
from datetime import date, time, timedelta
from hashlib import sha256
from io import BytesIO
import json
import math
from pathlib import Path, PurePosixPath
import posixpath
import re
from urllib.parse import unquote, urlsplit
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile, ZipFile, ZIP_DEFLATED

from lxml import etree as ET

from check_pptx_style import presentation_slide_parts
from delivery_preflight import NS, object_identity

REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
A = "{" + NS["a"] + "}"
P = "{" + NS["p"] + "}"
CTYPE = "[Content_Types].xml"
PRESENTATION = "ppt/presentation.xml"
REL_PART = re.compile(r"(?:^|/)_rels/([^/]+)\.rels$")
COMMENT = re.compile(r"(?:^|/)(?:comments?|commentAuthors|threadedComments|persons?|people)[^/]*(?:/|\.xml$)", re.I)
EXTRA = re.compile(r"(?:^|/)(?:customXml|tags|activeX|vba[^/]*|externalLinks|pivotCache|slideUpdateInfo|revision[^/]*|printerSettings|webExtensions|mediaData|ink|oleObjects)(?:/|\.|$)", re.I)
PATH_TEXT = re.compile(r"(?:\b[A-Za-z]:[\\/]|\\\\[^\\\s]+\\|file:/|/(?:Users|home|mnt)/)", re.I)
SAVE_MARKERS = {
    "{http://schemas.microsoft.com/office/powerpoint/2010/main}creationId",
    "{http://schemas.microsoft.com/office/powerpoint/2010/main}modId",
    "{http://schemas.microsoft.com/office/drawing/2014/main}creationId",
    "{http://schemas.microsoft.com/office/drawing/2014/main}modId",
}
META_TAGS = {"author", "creator", "lastModifiedBy", "creationId", "modId", "revision", "userId", "personId", "ICV", "KSOProductBuildVer"}
CHART_WORKBOOK_FAILURES = {"chart_cache_workbook_mismatch", "chart_workbook_invalid"}
RASTER = {".png", ".jpg", ".jpeg", ".gif", ".tif", ".tiff", ".bmp", ".webp"}


def hash_bytes(data):
    return sha256(data).hexdigest()


def xml(data):
    return ET.fromstring(data, parser=ET.XMLParser(resolve_entities=False, no_network=True, remove_comments=True, remove_pis=True))


def serialize(root):
    return ET.tostring(root, encoding="UTF-8", xml_declaration=True)


def local(tag):
    return ET.QName(tag).localname


def source_part(name):
    if name == "_rels/.rels":
        return ""
    leaf = REL_PART.search(name)
    if leaf:
        return posixpath.join(posixpath.dirname(posixpath.dirname(name)), leaf[1])
    return None


def target_part(owner, target):
    path = unquote(urlsplit(target).path)
    if not path:
        return owner
    return posixpath.normpath(path.lstrip("/") if path.startswith("/") else
                              posixpath.join(posixpath.dirname(owner), path))


def files(package):
    names = [name for name in package.namelist() if not name.endswith("/")]
    if len(set(names)) != len(names) or any(
            n.startswith("/") or "\\" in n or posixpath.normpath(n) != n or n.startswith("../")
            for n in names):
        raise ValueError("Duplicate or invalid package member")
    return {n: package.read(n) for n in names}


def relation_graph(parts):
    links = {}
    for name, data in parts.items():
        owner = source_part(name)
        if owner is not None:
            links[owner] = (name, xml(data))
    return links


def part_types(parts):
    manifest = xml(parts[CTYPE])
    extensions = {e.get("Extension", "").lower(): e.get("ContentType", "") for e in manifest
                  if e.get("Extension")}
    overrides = {unquote(e.get("PartName").lstrip("/")): e.get("ContentType", "") for e in manifest
                 if e.get("PartName")}
    return {name: overrides.get(name, extensions.get(name.rsplit(".", 1)[-1].lower(), ""))
            for name in parts}


def incoming_relationships(graph):
    kinds = {}
    for owner, (_, root) in graph.items():
        for rel in root:
            if rel.get("Target") and rel.get("TargetMode") != "External":
                kinds.setdefault(target_part(owner, rel.get("Target")), set()).add(
                    rel.get("Type", "").rsplit("/", 1)[-1].lower())
    return kinds


def is_comment(name, content_type, kinds):
    return bool(COMMENT.search(name) or {"comments", "comment", "commentauthors", "person",
                                              "persons", "threadedcomment", "threadedcomments"} & kinds
                or re.search(r"(?:comments?|commentAuthors|threadedComments|person)\+xml\Z", content_type, re.I))


def is_property(name, content_type, kinds):
    return (name.startswith("docProps/") or
            bool({"core-properties", "extended-properties", "custom-properties", "thumbnail"} & kinds)
            or "openxmlformats-package.core-properties" in content_type
            or content_type.endswith(("extended-properties+xml", "custom-properties+xml")))


def is_xlsx(name, content_type):
    return (name.lower().endswith(".xlsx") or content_type in {
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "application/vnd.ms-excel.sheet.macroEnabled.12"})


def remove_parts(parts, names):
    if not names:
        return
    for owner, (name, root) in relation_graph(parts).items():
        if owner in names:
            parts.pop(name, None)
            continue
        removed = [rel for rel in root if rel.get("TargetMode") != "External" and
                   target_part(owner, rel.get("Target", "")) in names]
        for rel in removed:
            root.remove(rel)
        if removed:
            parts[name] = serialize(root)
    types = xml(parts[CTYPE])
    overrides = [item for item in types if unquote(item.get("PartName", "").lstrip("/")) in names]
    for item in overrides:
        types.remove(item)
    if overrides:
        parts[CTYPE] = serialize(types)
    for name in names:
        parts.pop(name, None)


def reachable_parts(graph):
    seen = {CTYPE}
    pending = [""]
    while pending:
        owner = pending.pop()
        if owner in seen:
            continue
        seen.add(owner)
        if owner in graph:
            name, root = graph[owner]
            seen.add(name)
            pending.extend(target_part(owner, rel.get("Target", "")) for rel in root
                           if rel.get("TargetMode") != "External")
    return seen


def crop_picture(parts, graph, part, shape_id):
    """Use a new PNG so a shared image and its other instances stay intact."""
    from PIL import Image

    root = xml(parts[part])
    matches = root.xpath(".//p:pic[p:nvPicPr/p:cNvPr/@id=$id]", namespaces=NS, id=str(shape_id))
    if len(matches) != 1:
        raise ValueError(f"Expected one picture {shape_id} in {part}")
    picture = matches[0]
    fill = picture.find(P + "blipFill")
    if fill is None:
        raise ValueError("Picture has no native blip fill")
    rect = fill.find(A + "srcRect")
    blip = fill.find(A + "blip")
    if rect is None or blip is None or blip.get(R + "link") or fill.find(A + "tile") is not None:
        raise ValueError("Crop requires an embedded single raster picture with stretch fill and a source rectangle")
    if len(blip):
        raise ValueError("Review alternate image sources and picture effects before cropping")
    margins = {side: int(rect.get(side, "0")) for side in "ltrb"}
    if min(margins.values()) < 0 or not any(margins.values()):
        raise ValueError("Crop requires positive clipping without padded edges")
    rel_name, rels = graph[part]
    image_rel = next(rel for rel in rels if rel.get("Id") == blip.get(R + "embed"))
    old = target_part(part, image_rel.get("Target"))
    if PurePosixPath(old).suffix.lower() not in RASTER:
        raise ValueError("Crop requires a supported raster image")
    with Image.open(BytesIO(parts[old])) as image:
        if getattr(image, "n_frames", 1) != 1 or image.getexif().get(274, 1) != 1:
            raise ValueError("Crop requires one still image with default orientation")
        w, h = image.size
        # Round inward so no clipped pixels survive in the output file.
        box = ((w * margins["l"] + 99999) // 100000, (h * margins["t"] + 99999) // 100000,
               w * (100000 - margins["r"]) // 100000, h * (100000 - margins["b"]) // 100000)
        if box[2] <= box[0] or box[3] <= box[1]:
            raise ValueError("Crop has no surviving pixels")
        buffer = BytesIO()
        pixels = image.convert("RGBA").crop(box)
        pixels.info.clear()
        pixels.save(buffer, format="PNG", **({"icc_profile": image.info["icc_profile"]} if image.info.get("icc_profile") else {}))
    data = buffer.getvalue()
    new = "ppt/media/cropped-" + hash_bytes(data) + ".png"
    parts[new] = data
    ids = {rel.get("Id") for rel in rels}
    new_id = next(f"rId{i}" for i in range(1, len(ids) + 2) if f"rId{i}" not in ids)
    ET.SubElement(rels, REL + "Relationship", Id=new_id, Type=image_rel.get("Type"),
                  Target=posixpath.relpath(new, posixpath.dirname(part)))
    blip.set(R + "embed", new_id)
    fill.remove(rect)
    if not any(image_rel.get("Id") in n.attrib.values() for n in root.iter()):
        rels.remove(image_rel)
    parts[part] = serialize(root)
    parts[rel_name] = serialize(rels)
    types = xml(parts[CTYPE])
    if not any(e.get("Extension", "").lower() == "png" for e in types):
        ET.SubElement(types, "{" + ET.QName(types).namespace + "}Default", Extension="png", ContentType="image/png")
        parts[CTYPE] = serialize(types)
    return old


def strip_save_markers(parts):
    for name, data in parts.items():
        if not name.startswith("ppt/") or not name.endswith(".xml") or not (
                b"creationId" in data or b"modId" in data):
            continue
        root = xml(data)
        changed = False
        for marker in list(root.iter(*SAVE_MARKERS)):
            wrapper = marker.getparent()
            if wrapper is None or local(wrapper.tag) != "ext":
                continue
            wrapper.remove(marker)
            changed = True
            if not len(wrapper):
                ext_list = wrapper.getparent()
                ext_list.remove(wrapper)
                if not len(ext_list):
                    ext_list.getparent().remove(ext_list)
        if changed:
            parts[name] = serialize(root)


def cleaned_parts(parts, pages, plan):
    if not isinstance(plan, dict) or plan.keys() - {
            "strip_properties", "strip_save_markers", "drop_notes", "drop_comments", "crop_pictures", "prune_orphans"}:
        raise ValueError("Invalid release-copy plan")
    for flag in ("strip_properties", "strip_save_markers", "drop_comments", "prune_orphans"):
        if flag in plan and type(plan[flag]) is not bool:
            raise ValueError(f"{flag} must be a boolean")
    graph = relation_graph(parts)
    types, incoming = part_types(parts), incoming_relationships(graph)
    dropping = set()
    if plan.get("strip_properties", True):
        dropping.update(name for name, content_type in types.items()
                        if is_property(name, content_type, incoming.get(name, set())))
    for page in plan.get("drop_notes", []):
        if type(page) is not int or not 1 <= page <= len(pages):
            raise ValueError("Unknown notes page")
        _, links = graph[pages[page - 1]]
        matches = {target_part(pages[page - 1], rel.get("Target")) for rel in links
                   if rel.get("Type", "").endswith("/notesSlide") and rel.get("TargetMode") != "External"}
        if len(matches) != 1 or not all(part in parts and (
                "notesslide" in incoming.get(part, set()) and xml(parts[part]).tag == P + "notes")
                for part in matches):
            raise ValueError(f"No unambiguous notes part for page {page}")
        dropping.update(matches)
    if plan.get("drop_comments", False):
        dropping.update(name for name, content_type in types.items() if source_part(name) is None
                        and is_comment(name, content_type, incoming.get(name, set())))
    old_images = set()
    for item in plan.get("crop_pictures", []):
        page, key = item["slide"], item["shape_id"]
        if type(page) is not int or not 1 <= page <= len(pages) or type(key) is not int or key < 1:
            raise ValueError("Crop must identify a slide and an existing picture")
        old_images.add(crop_picture(parts, relation_graph(parts), pages[page - 1], key))
    remove_parts(parts, dropping)
    if plan.get("strip_save_markers", True):
        strip_save_markers(parts)
    live = reachable_parts(relation_graph(parts))
    # Remove superseded crops only when there are no other references anywhere in the package.
    referenced = {target_part(owner, rel.get("Target", "")) for owner, (_, rels) in relation_graph(parts).items()
                  for rel in rels if rel.get("TargetMode") != "External"}
    remove_parts(parts, (set(parts) - live) if plan.get("prune_orphans") else old_images - referenced)
    return parts


def write_copy(path, parts):
    with ZipFile(path, "x", ZIP_DEFLATED) as package:
        for name, data in sorted(parts.items()):
            package.writestr(name, data)


def slide_order(parts, pages):
    root = xml(parts[PRESENTATION])
    settings = root.find(P + "showPr")
    if settings is None and "ppt/presProps.xml" in parts:
        settings = xml(parts["ppt/presProps.xml"]).find(P + "showPr")
    if settings is not None:
        if settings.find(P + "custShow") is not None:
            return None
        positions = settings.find(P + "sldRg")
        if positions is not None:
            low, high = int(positions.get("st")), int(positions.get("end"))
            if not 1 <= low <= high <= len(pages):
                raise ValueError("Invalid active slide range")
            return [p for p in range(low, high + 1) if p <= len(pages)
                    and xml(parts[pages[p - 1]]).get("show") not in {"0", "false"}]
    return [p for p, name in enumerate(pages, 1) if xml(parts[name]).get("show") not in {"0", "false"}]


def image_metadata(data):
    from PIL import Image

    with Image.open(BytesIO(data)) as image:
        return sorted(set(image.info) - {"jfif", "jfif_version", "jfif_unit", "jfif_density",
                       "transparency", "dpi", "gamma", "srgb", "icc_profile", "background",
                       "duration", "loop", "version", "extension", "aspect"})


def cached_values(chart, workbook):
    """Compare supported A1 caches to workbook values, preserving sparse point indexes."""
    from openpyxl import load_workbook
    from openpyxl.utils.cell import range_boundaries
    from openpyxl.utils.datetime import to_excel

    book = load_workbook(BytesIO(workbook), read_only=True, data_only=True)
    formulas = None
    try:
        found = False
        for ref in chart.xpath(".//*[local-name()='numRef' or local-name()='strRef' or local-name()='multiLvlStrRef']"):
            found = True
            formula = ref.xpath("string(./*[local-name()='f'])")
            match = re.fullmatch(r"(?:'((?:[^']|'')+)'|([^'!\[\]]+))!(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)", formula)
            cache = ref.xpath("./*[local-name()='numCache' or local-name()='strCache']")
            if not match or len(cache) != 1:
                yield ("chart_cache_range_pending", formula)
                continue
            sheet = (match[1] or match[2]).replace("''", "'")
            x1, y1, x2, y2 = range_boundaries(match[3])
            if sheet not in book.sheetnames or (x1 != x2 and y1 != y2) or (x2-x1+1)*(y2-y1+1) > 100000:
                yield ("chart_cache_range_pending", formula)
                continue
            values = [v for row in book[sheet].iter_rows(min_row=y1, max_row=y2, min_col=x1,
                       max_col=x2, values_only=True) for v in row]
            points = cache[0].xpath("./*[local-name()='pt']")
            actual = {int(pt.get("idx")): pt.xpath("string(./*[local-name()='v'])") for pt in points}
            count = cache[0].xpath("string(./*[local-name()='ptCount']/@val)")
            numeric = local(ref.tag) == "numRef"
            if not numeric and any(isinstance(value, (date, time, timedelta)) for value in values):
                yield ("chart_cache_range_pending", formula)
                continue
            if numeric:
                values = [to_excel(value, book.epoch) if isinstance(value, (date, time, timedelta)) else value
                          for value in values]
            try:
                expected = {i: float(v) if numeric else str(v) for i, v in enumerate(values) if v is not None}
                equal = all(str(expected[i]) == v if not numeric else
                            abs(expected[i] - float(v)) <= 1e-10 * max(1, abs(expected[i]))
                            for i, v in actual.items()) if actual.keys() == expected.keys() else False
            except (KeyError, ValueError, TypeError):
                equal = False
            if count != str(len(values)) or len(points) != len(actual) or not equal:
                if any(value is None for value in values):
                    if formulas is None:
                        formulas = load_workbook(BytesIO(workbook), read_only=True, data_only=False)
                    cells = [cell for row in formulas[sheet].iter_rows(min_row=y1, max_row=y2, min_col=x1, max_col=x2)
                             for cell in row]
                    if any(value is None and cell.data_type == "f" for value, cell in zip(values, cells)):
                        yield ("chart_cache_range_pending", formula)
                        continue
                yield ("chart_cache_workbook_mismatch", formula)
        if not found:
            yield ("chart_cache_range_pending", "No supported workbook reference")
    finally:
        book.close()
        if formulas is not None:
            formulas.close()


def chart_workbook_findings(root, resolve_workbook, *, require_workbook=False):
    """Compare chart data through the same checks for work files and recipient copies."""
    sources = root.xpath(".//*[local-name()='externalData']")
    if require_workbook and not sources:
        yield "chart_workbook_pending", {"reason": "no_embedded_workbook_reference"}
    for source in sources:
        rid = source.get(R + "id")
        target, workbook = resolve_workbook(rid)
        if workbook is None:
            detail = {"workbook": target} if target else {"relationship": rid}
            yield "chart_workbook_pending", detail
            continue
        try:
            for kind, formula in cached_values(root, workbook):
                yield kind, {"formula": formula, "workbook_digest": hash_bytes(workbook)}
        except (BadZipFile, ET.XMLSyntaxError, ParseError, KeyError) as error:
            yield "chart_workbook_invalid", {"error_type": type(error).__name__, "workbook": target}
        except Exception as error:
            # Unsupported workbook encodings and unavailable parsers require a data review.
            yield "chart_workbook_pending", {"error_type": type(error).__name__, "workbook": target}


AUTOMATIC_SHAPE_NAME = re.compile(
    r"(?:(?:Title|Content Placeholder|Text Placeholder|Picture Placeholder|"
    r"Date Placeholder|Footer Placeholder|Slide Number Placeholder|TextBox|Text Box|"
    r"Rectangle|Rounded Rectangle|Oval|Line|Straight Connector|Picture|Table|Chart|"
    r"Group|Freeform|Graphic|Object|Subtitle|Slide Image|Notes Placeholder|Vertical Title|Vertical Text Placeholder|Media Placeholder|Object Placeholder) \d+|"
    r"(?:标题|副标题|内容占位符|文本占位符|日期占位符|页脚占位符|幻灯片编号占位符|"
    r"文本框|图片|图表|表格|组合|直线|连接符|椭圆|矩形|任意多边形)(?:[:：]\s*(?:形状|圆角))?\s*\d+"
    r"|封面标题|空白起稿页面标题|空白起稿页首分隔线)", re.I
)
SHAPE_TAGS = {P + typ for typ in ("sp", "pic", "cxnSp", "graphicFrame", "grpSp", "contentPart")}
IDENTITY_TRANSFORM = (1, 0, 0, 1, 0, 0)


def apply_transform(matrix, x, y):
    a, b, c, d, e, f = matrix
    return a * x + c * y + e, b * x + d * y + f


def compose(outer, inner):
    a, b, c, d, e, f = outer
    g, h, i, j, x, y = inner
    return a*g + c*h, b*g + d*h, a*i + c*j, b*i + d*j, a*x + c*y + e, b*x + d*y + f


def shape_frame(node, parent):
    transform = next((node.find(path, NS) for path in ("p:spPr/a:xfrm", "p:xfrm", "p:grpSpPr/a:xfrm")
                      if node.find(path, NS) is not None), None)
    if transform is None:
        return None, None, False
    off, ext = transform.find(A + "off"), transform.find(A + "ext")
    if off is None or ext is None:
        return None, None, False
    x, y, width, height = (int(child.attrib[key]) for child, key in
                            ((off, "x"), (off, "y"), (ext, "cx"), (ext, "cy")))
    angle = math.radians(int(transform.get("rot", 0)) / 60000)
    cos, sin = math.cos(angle), math.sin(angle)
    flip_x, flip_y = (-1 if transform.get(key) in {"1", "true"} else 1 for key in ("flipH", "flipV"))
    a, b, c, d = cos * flip_x, sin * flip_x, -sin * flip_y, cos * flip_y
    place = compose(parent, (a, b, c, d, x + width / 2 - a * width / 2 - c * height / 2,
                             y + height / 2 - b * width / 2 - d * height / 2))
    points = [apply_transform(place, xx, yy) for xx, yy in ((0, 0), (width, 0), (width, height), (0, height))]
    xs, ys = zip(*points)
    bounds = (min(xs), min(ys), max(xs), max(ys))
    aligned = min(abs(place[1]) + abs(place[2]), abs(place[0]) + abs(place[3])) < 1e-9
    child_matrix = None
    if node.tag == P + "grpSp":
        child_off, child_ext = transform.find(A + "chOff"), transform.find(A + "chExt")
        if child_off is not None and child_ext is not None:
            cx, cy = int(child_ext.attrib["cx"]), int(child_ext.attrib["cy"])
            if cx > 0 and cy > 0:
                sx, sy = width / cx, height / cy
                child_matrix = compose(place, (sx, 0, 0, sy, -sx * int(child_off.attrib["x"]),
                                               -sy * int(child_off.attrib["y"])))
    return bounds, child_matrix, aligned


def positioned_shapes(tree, parent=IDENTITY_TRANSFORM):
    for node in tree:
        if node.tag not in SHAPE_TAGS:
            continue
        identity = object_identity(node)
        if identity is None or identity.get("hidden") in {"true", "1"}:
            continue
        try:
            bounds, children, aligned = shape_frame(node, parent) if parent is not None else (None, None, False)
        except (ValueError, KeyError, OverflowError):
            bounds, children, aligned = None, None, False
        yield node, identity.get("id"), bounds, aligned
        if node.tag == P + "grpSp":
            yield from positioned_shapes(node, children)


def transparent_text(node):
    return bool(node.xpath(
        "./p:txBody//a:rPr/a:noFill | ./p:txBody//a:defRPr/a:noFill | "
        "./p:txBody//a:rPr/a:solidFill/*/a:alpha[@val='0'] | "
        "./p:txBody//a:defRPr/a:solidFill/*/a:alpha[@val='0'] | "
        "./p:txBody//a:rPr/a:solidFill/*/a:alphaMod[@val='0']",
        namespaces=NS,
    ))


def opaque_rectangle(node):
    paint = node.find("p:spPr/a:solidFill", NS)
    geometry = node.find("p:spPr/a:prstGeom", NS)
    return (geometry is not None and geometry.get("prst") == "rect" and paint is not None and len(paint) == 1
            and not any(local(n.tag) in {"alpha", "alphaMod", "alphaOff"} for n in paint.iter()))


def drawing_findings(root, dimensions):
    tree = root.find("p:cSld/p:spTree", NS)
    if tree is None:
        return
    for identity in tree.iter(P + "cNvPr"):
        name = (identity.get("name") or "").strip()
        if not name or is_template_heading(name) or AUTOMATIC_SHAPE_NAME.fullmatch(name):
            continue
        shape = identity.getparent().getparent()
        if (root.tag == P + "sldMaster" and shape.tag == P + "sp"
                and identity.get("name") == "Title Placeholder 1"
                and shape.find("p:nvSpPr/p:nvPr/p:ph[@type='title']", NS) is not None):
            continue
        yield "custom_object_name", {"shape_id": identity.get("id")}
    cover_rectangles = []
    # Shape order is the paint order within this slide, layout or master.
    for node, ident, bounds, aligned in reversed(list(positioned_shapes(tree))):
        text = any((t.text or "").strip() for t in node.findall("p:txBody//a:t", NS))
        placeholder = node.find("p:nvSpPr/p:nvPr/p:ph", NS) is not None
        payload = text or node.tag in {P + "pic", P + "graphicFrame", P + "contentPart"}
        if text and root.tag in {P + "sldMaster", P + "sldLayout"} and not placeholder:
            yield "master_or_layout_text", {"shape_id": ident}
        if text and transparent_text(node):
            yield "transparent_text_review", {"shape_id": ident}
        if bounds is None:
            if not placeholder and (payload or node.tag == P + "grpSp"):
                yield "object_geometry_review", {"shape_id": ident}
            continue
        left, top, right, bottom = bounds
        if dimensions is not None:
            width, height = dimensions
            if left < -1 or top < -1 or right > width + 1 or bottom > height + 1:
                off_page = right <= 0 or bottom <= 0 or left >= width or top >= height
                yield "off_slide_object", {"shape_id": ident, "extent": "full" if off_page else "partial"}
        if payload:
            for cover_id, (x0, y0, x1, y1) in cover_rectangles:
                if x0 <= left and y0 <= top and x1 >= right and y1 >= bottom:
                    yield "covered_object_review", {"shape_id": ident, "cover_shape_id": cover_id}
                    break
        if aligned and opaque_rectangle(node):
            cover_rectangles.append((ident, bounds))


def inspect(path, approvals=None, required_pages=()):
    raw = path.read_bytes()
    with ZipFile(BytesIO(raw)) as package:
        pages = presentation_slide_parts(package)
        parts = files(package)
    graph = relation_graph(parts)
    types, incoming = part_types(parts), incoming_relationships(graph)
    findings = []
    approvals = {} if approvals is None else approvals
    if not isinstance(approvals, dict) or any(not isinstance(v, str) or not v.strip() for v in approvals.values()):
        raise ValueError("Approvals must map finding IDs to nonempty publication purposes")

    def resources_digest(name):
        closure = reachable_parts({**graph, "": ("", [dict(Target=name)])})
        material = [(n, hash_bytes(parts[n])) for n in sorted(closure) if n in parts]
        return hash_bytes(json.dumps(material).encode())

    def flag(kind, name, *, blocking=False, **detail):
        material = [kind, name, hash_bytes(parts.get(name, b"")), detail]
        key = hash_bytes(json.dumps(material, ensure_ascii=False, sort_keys=True).encode())
        approval = approvals.get(key)
        findings.append(dict(kind=kind, part=name, id=key,
                             status="FAIL" if blocking else ("APPROVED" if approval else "NOT_VERIFIED"),
                             detail=detail, **({"purpose": approval} if approval and not blocking else {})))

    live = reachable_parts(graph)
    roots = graph.get("", ("", []))[1]
    if len([r for r in roots if r.get("Type", "").endswith("/officeDocument")
            and r.get("TargetMode") != "External" and target_part("", r.get("Target")) == PRESENTATION]) != 1:
        flag("invalid_office_document_entry", "_rels/.rels", blocking=True)
    if not pages or len(set(pages)) != len(pages):
        flag("invalid_slide_inventory", PRESENTATION, blocking=True)
    types_xml = xml(parts[CTYPE])
    overrides = {unquote(item.get("PartName", "").lstrip("/")) for item in types_xml if item.get("PartName")}
    defaults = {item.get("Extension", "").lower() for item in types_xml if item.get("Extension")}
    for name in sorted(overrides - parts.keys()):
        flag("content_type_without_part", name, blocking=True)
    for name in parts.keys() - overrides - {CTYPE}:
        if name.rsplit(".", 1)[-1].lower() not in defaults:
            flag("part_without_content_type", name, blocking=True)
    size = xml(parts[PRESENTATION]).find(P + "sldSz")
    dimensions = tuple(int(size.attrib[k]) for k in ("cx", "cy")) if size is not None else None
    if not dimensions or min(dimensions) <= 0:
        flag("slide_geometry_unavailable", PRESENTATION)
        dimensions = None
    order = slide_order(parts, pages)
    if order is None:
        flag("custom_slideshow_selection", PRESENTATION, blocking=bool(required_pages))
    else:
        for page in required_pages:
            if page not in order:
                flag("required_slide_not_shown", PRESENTATION, blocking=True, slide=page)
    for owner, (rel_name, root) in graph.items():
        ids = Counter(rel.get("Id") for rel in root)
        for rel in root:
            target = rel.get("Target")
            rid = rel.get("Id")
            if not target or not rid or ids[rid] != 1:
                flag("invalid_relationship", rel_name, blocking=True, relationship=rid)
            elif rel.get("TargetMode") == "External":
                category = "external_file_or_path" if PATH_TEXT.search(target) else "external_link"
                flag(category, rel_name, relationship=rid, relationship_type=rel.get("Type"),
                     target_digest=hash_bytes(target.encode()), blocking=category == "external_file_or_path")
            elif target_part(owner, target) not in parts:
                flag("dangling_relationship", rel_name, blocking=True, relationship=rid)
    for i, name in enumerate(pages, 1):
        root = xml(parts[name])
        if root.get("show") in {"0", "false"}:
            flag("hidden_slide", name, slide=i, resources_digest=resources_digest(name))
    for name, data in sorted(parts.items()):
        content_type = types[name]
        kinds = incoming.get(name, set())
        comment = is_comment(name, content_type, kinds)
        if name not in live:
            flag("unreferenced_part", name, blocking=True)
        if is_property(name, content_type, kinds):
            flag("document_properties", name)
        elif "notesslide" in kinds or content_type.endswith("notesSlide+xml"):
            root = xml(data)
            if root.xpath(".//a:t[normalize-space()]", namespaces=NS) or any(
                    not rel.get("Type", "").endswith(("/notesMaster", "/slide"))
                    for rel in graph.get(name, ("", []))[1]):
                flag("speaker_notes", name, resources_digest=resources_digest(name))
        elif comment:
            flag("comments_or_identities", name)
        elif EXTRA.search(name) or {"customxml", "tags", "vbaproject", "oleobject",
                                    "control", "pivotcachedefinition", "pivotcacherecords",
                                    "printersettings"} & kinds:
            flag("extra_data_part", name)
        if name.startswith("ppt/media/") or content_type.startswith(("image/", "audio/", "video/")) or (
                {"image", "audio", "video", "media"} & kinds):
            try:
                suffix = PurePosixPath(name).suffix.lower()
                if suffix in RASTER or content_type in {"image/png", "image/jpeg", "image/tiff", "image/gif",
                                                        "image/bmp", "image/webp"}:
                    if metadata := image_metadata(data):
                        flag("image_metadata", name, fields=metadata)
                else:
                    flag("media_inspection_required", name)
            except (ImportError, OSError, ValueError):
                flag("media_inspection_required", name)
        if "/embeddings/" in name or "package" in kinds or is_xlsx(name, content_type):
            flag("embedded_data", name)
            if is_xlsx(name, content_type):
                try:
                    with ZipFile(BytesIO(data)) as book:
                        for item, payload in files(book).items():
                            if (item.startswith("docProps/") or EXTRA.search(item) or COMMENT.search(item)
                                    or re.search(r"sharedStrings|calcChain|connections|definedNames|queries", item, re.I)
                                    or item.startswith(("xl/worksheets/", "xl/workbook")) and item.endswith(".xml")):
                                flag("workbook_part_review", name, member=item, digest=hash_bytes(payload))
                            if item == "xl/workbook.xml":
                                manifest = xml(payload)
                                for sheet in manifest.xpath(".//*[local-name()='sheet' and @state and @state!='visible']"):
                                    flag("hidden_workbook_sheet", name, sheet_id=sheet.get("sheetId"),
                                         sheet_name_digest=hash_bytes(sheet.get("name", "").encode()))
                                if manifest.xpath(".//*[local-name()='definedNames' or local-name()='externalReferences']"):
                                    flag("workbook_cached_names_or_links", name)
                            if item.endswith(".rels") and any(r.get("TargetMode") == "External" for r in xml(payload)):
                                flag("external_workbook_relationship", name, member=item)
                except (BadZipFile, OSError, ValueError, ET.XMLSyntaxError):
                    flag("unreadable_embedded_workbook", name, blocking=True)
        if not (name.endswith(".xml") or content_type.endswith("+xml")) or name == CTYPE:
            continue
        root = xml(data)
        known_rel_ids = {rel.get("Id") for rel in graph.get(name, ("", []))[1]}
        missing_rel_ids = {value for node in root.iter() for key, value in node.attrib.items()
                           if key.startswith(R) and value not in known_rel_ids}
        if missing_rel_ids:
            flag("unbound_relationship_reference", name, blocking=True, ids=sorted(missing_rel_ids))
        if root.tag in {P + "sld", P + "sldLayout", P + "sldMaster"}:
            for kind, location in drawing_findings(root, dimensions):
                flag(kind, name, **location)
        if not comment and (name.startswith("ppt/") or "presentationml" in content_type or
                            "drawingml" in content_type):
            for node in root.iter():
                tag = local(node.tag)
                if tag in META_TAGS or META_TAGS.intersection(map(local, node.attrib)):
                    flag("revision_or_identity_marker", name, element=tag)
                if tag == "cNvPr":
                    if node.get("hidden") in {"1", "true"}:
                        flag("hidden_object", name, shape_id=node.get("id"))
                    if node.get("descr") or node.get("title"):
                        flag("object_description", name, shape_id=node.get("id"))
                if tag == "srcRect" and any(int(v) for v in node.attrib.values()):
                    flag("cropped_source_pixels", name)
                if any(PATH_TEXT.search(v) for v in (node.text or "", *node.attrib.values())):
                    flag("local_path_text", name, element=tag, blocking=True)
        if ((name.startswith("ppt/charts/") or {"chart", "chartex"} & kinds or
             content_type.endswith((".chart+xml", ".chartex+xml"))) and
                root.xpath(".//*[local-name()='chart' or local-name()='externalData']")):
            if root.xpath(".//*[local-name()='numCache' or local-name()='strCache' or local-name()='multiLvlStrCache' or local-name()='numLit' or local-name()='strLit']"):
                flag("chart_cache_data", name)
            def resolve_workbook(rid):
                linked = [r for r in graph.get(name, ("", []))[1] if r.get("Id") == rid]
                if len(linked) != 1 or linked[0].get("TargetMode") == "External":
                    return None, None
                target = target_part(name, linked[0].get("Target"))
                if target not in parts or not is_xlsx(target, types[target]):
                    return target, None
                return target, parts[target]

            for kind, detail in chart_workbook_findings(root, resolve_workbook):
                flag(kind, name, blocking=kind in CHART_WORKBOOK_FAILURES, **detail)
    known_ids = {item["id"] for item in findings}
    for stale in set(approvals) - known_ids:
        flag("stale_approval", PRESENTATION, blocking=True, approval_id=stale)
    counts = Counter(item["status"] for item in findings)
    return dict(pptx_sha256=hash_bytes(raw), slide_count=len(pages),
                slideshow_order=order, status=("FAIL" if counts["FAIL"] else
                "NOT_VERIFIED" if counts["NOT_VERIFIED"] else "PASS"), findings=findings)


def verify_projection(source, recipient, plan):
    if source.samefile(recipient):
        raise ValueError("The recipient must be a separate saved file")
    source_data, recipient_data = source.read_bytes(), recipient.read_bytes()
    with ZipFile(BytesIO(source_data)) as package:
        expected = cleaned_parts(files(package), presentation_slide_parts(package), plan)
    with ZipFile(BytesIO(recipient_data)) as package:
        actual = files(package)
    changed = sorted(name for name in expected.keys() | actual.keys()
                     if expected.get(name) != actual.get(name))
    return {"source_sha256": hash_bytes(source_data),
            "recipient_sha256": hash_bytes(recipient_data),
            "status": "FAIL" if changed else "PASS", "unexpected_parts": changed}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    scan = sub.add_parser("check")
    scan.add_argument("pptx", type=Path)
    scan.add_argument("--approvals", type=Path)
    scan.add_argument("--required-page", type=int, action="append", default=[])
    scan.add_argument("--output", type=Path)
    clean = sub.add_parser("copy")
    clean.add_argument("source", type=Path)
    clean.add_argument("recipient", type=Path)
    clean.add_argument("--plan", type=Path)
    compare = sub.add_parser("verify")
    compare.add_argument("source", type=Path)
    compare.add_argument("recipient", type=Path)
    compare.add_argument("--plan", type=Path)
    args = parser.parse_args()
    plan = json.loads(args.plan.read_text("utf-8-sig")) if getattr(args, "plan", None) else {}
    if args.command == "copy":
        with ZipFile(args.source) as package:
            parts = cleaned_parts(files(package), presentation_slide_parts(package), plan)
        write_copy(args.recipient, parts)
        return 0
    if args.command == "verify":
        result = verify_projection(args.source, args.recipient, plan)
    else:
        if args.output and args.output.resolve() in {p.resolve() for p in (args.pptx, args.approvals) if p}:
            parser.error("Report must not overwrite an input")
        approvals = json.loads(args.approvals.read_text("utf-8-sig")) if args.approvals else {}
        try:
            result = inspect(args.pptx, approvals, args.required_page)
        except (BadZipFile, OSError, ValueError, TypeError, KeyError, ET.XMLSyntaxError) as exc:
            parser.error(str(exc))
    report = json.dumps(result, ensure_ascii=False, indent=2)
    if getattr(args, "output", None):
        args.output.write_text(report + "\n", "utf-8")
    print(report)
    return {"PASS": 0, "FAIL": 1, "NOT_VERIFIED": 2}[result["status"]]


if __name__ == "__main__":
    raise SystemExit(main())
