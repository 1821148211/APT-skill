"""Read slide geometry and validate optional explicit textbox declarations."""
from copy import deepcopy
from hashlib import sha256
from math import isfinite
from pathlib import Path
import posixpath
import re
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from delivery_preflight import (
    NS, EMU_PER_PT, drawing_objects, explicit_text_colors, family_name, inspect_object, object_identity, object_kind,
    object_text, relationships,
)


from native_style import (
    TEXT_PROFILES, FIXED_LABELS, PALE_LABELS, PAPER_FIELDS, PAPER_ROLES, PAPER_OPENING_ROLES, SHAPE_LABEL_ROLES, BODY_FILLED_TITLES, NATIVE_KINDS, source_label, read_role, prop_of, box_pt
)

COVER_FIELDS = {"cover_title", "presenter", "affiliation", "date"}
DECLARATION = {
    "role", "name", "shape_id", "text", "font_pt", "font", "text_rgb", "bold", "line_spacing",
    "height_pt", "width_pt", "position_pt", "position_tolerance_pt", "line_pt", "arrow_ends",
    "bullet", "bullet_font", "baseline_runs", "exception", "geometry", "attachments", "chart_cache", "chart_font", "visible_spacing", "group_spacing", "title_id",
    "stage_label_ids", "emphasis_runs", "summary_multiline", "bullet_hang_pt", "stroke_rgb", "table_header_rows", "native_textbox", "capsule",
    "frame_id", "figure_ids", "peer_group", "allowed_changes", "table_filled_rows",
    "fit_width", "rule_exceptions", "normalize_style", "node_text_role", "bottom_text_ids", "body_usage", "outline_usage",
}
OBJECT_CHANGES = {"text", "text_style", "geometry", "height", "fill_stroke", "relationships", "order", "add"}
LAYOUT_EXCEPTIONS = {
    "heading_gap_pt": {"heading"},
    "textbox_insets_pt": TEXT_PROFILES.keys() - FIXED_LABELS,
    "summary_bottom_pt": {"summary_label"},
    "source_bottom_pt": {"source"},
}
POSITION_KEYS = {"x", "y"}
ARTIFACT_NAMESPACE = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
CHART_NS = {**NS, "c": ARTIFACT_NAMESPACE[1:-1]}
CHART_EX_NS = "http://schemas.microsoft.com/office/drawing/2014/chartex"
SHAPE_TAGS = {"sp", "pic", "cxnSp", "graphicFrame", "grpSp", "contentPart"}
SHA = re.compile(r"[a-fA-F0-9]{64}\Z")
REVISION_RESOURCE = re.compile(r"ppt/(?:charts/.+|media/.+|embeddings/.+|notesSlides/.+|slides/_rels/.+\.rels)\Z")


def number(value):
    return type(value) in {int, float} and isfinite(value)


def nonempty(value):
    return isinstance(value, str) and bool(value.strip())


def digest(value):
    return isinstance(value, str) and SHA.fullmatch(value) is not None


def fields(value, required, allowed, where):
    if not isinstance(value, dict):
        raise ValueError(f"{where} must be an object")
    if missing := required - value.keys():
        raise ValueError(f"{where} missing fields: {', '.join(sorted(missing))}")
    if unknown := value.keys() - allowed:
        raise ValueError(f"{where} unknown fields: {', '.join(sorted(unknown))}")


def validate_role(spec, where):
    fields(spec, {"role"}, DECLARATION, where)
    role = spec["role"]
    if not isinstance(role, str) or role not in TEXT_PROFILES.keys() | NATIVE_KINDS.keys():
        raise ValueError(f"{where} unknown role {role!r}")
    if ("name" in spec) == ("shape_id" in spec):
        raise ValueError(f"{where} requires exactly one object identity")
    if "name" in spec and not nonempty(spec["name"]):
        raise ValueError(f"{where} requires a nonempty name")
    if "shape_id" in spec and (type(spec["shape_id"]) is not int or spec["shape_id"] < 1):
        raise ValueError(f"{where} requires a positive integer shape_id")
    for key in ("height_pt", "width_pt", "line_pt", "position_tolerance_pt"):
        if key in spec and (not number(spec[key]) or spec[key] < 0):
            raise ValueError(f"{where}.{key} requires a nonnegative point value")
    for key in ("font_pt", "line_spacing"):
        if key not in spec:
            continue
        values = spec[key] if isinstance(spec[key], list) else [spec[key]]
        if not values or any(not number(value) or value <= 0 for value in values):
            raise ValueError(f"{where}.{key} requires positive values")
    if "bold" in spec:
        values = spec["bold"] if isinstance(spec["bold"], list) else [spec["bold"]]
        if not values or any(type(value) is not bool for value in values):
            raise ValueError(f"{where}.bold needs boolean values")
    for key in ("text", "font", "bullet", "bullet_font", "geometry", "exception"):
        if key in spec and not nonempty(spec[key]):
            raise ValueError(f"{where}.{key} requires nonempty text")
    if "fit_width" in spec and (spec["fit_width"] is not True
            or spec.get("native_textbox") is not True or not nonempty(spec.get("text"))):
        raise ValueError(f"{where}.fit_width requires native_textbox and the expected text")
    if "text_rgb" in spec:
        colors = spec["text_rgb"] if isinstance(spec["text_rgb"], list) else [spec["text_rgb"]]
        if not colors or any(not isinstance(v, str) or not re.fullmatch(r"#?[a-fA-F0-9]{6}", v) for v in colors):
            raise ValueError(f"{where}.text_rgb requires six-digit RGB colors")
    if "stroke_rgb" in spec and (role != "frame" or not isinstance(spec["stroke_rgb"], str)
                                 or not re.fullmatch(r"#?[a-fA-F0-9]{6}", spec["stroke_rgb"])):
        raise ValueError(f"{where}.stroke_rgb requires six-digit RGB for a frame")
    if "outline_usage" in spec and (
            role != "shape" or spec["outline_usage"] not in ("locator", "numbered_evidence", "decoration")
            or "exception" not in spec):
        raise ValueError(f"{where}.outline_usage requires a shape and a reason for its specific non-frame use")
    if role == "pale_long_label" and spec.get("geometry", "rect") != "rect":
        raise ValueError(f"{where}.pale_long_label uses rectangular geometry")
    if "native_textbox" in spec and (spec["native_textbox"] is not True or role not in TEXT_PROFILES or role in FIXED_LABELS):
        raise ValueError(f"{where}.native_textbox requires an ordinary textbox role and true")
    if "capsule" in spec and (spec["capsule"] is not True or role not in {"dark_capsule", "dark_label", "pale_label"}
                             or spec.get("geometry", "roundRect") != "roundRect"):
        raise ValueError(f"{where}.capsule requires a capsule label role and roundRect geometry")
    if "frame_id" in spec and (role != "dark_label" or type(spec["frame_id"]) is not int or spec["frame_id"] < 1):
        raise ValueError(f"{where}.frame_id requires a dark_label and a positive frame ID")
    if "figure_ids" in spec:
        ids = spec["figure_ids"]
        if (role != "figure_title" or not isinstance(ids, list) or not ids
                or any(type(key) is not int or key < 1 for key in ids) or len(ids) != len(set(ids))):
            raise ValueError(f"{where}.figure_ids requires a figure_title and distinct positive object IDs")
    if "bottom_text_ids" in spec:
        ids = spec["bottom_text_ids"]
        if (role != "frame" or not isinstance(ids, list) or not ids
                or any(type(key) is not int or key < 1 for key in ids) or len(ids) != len(set(ids))):
            raise ValueError(f"{where}.bottom_text_ids requires a frame and distinct positive textbox IDs")
    if "peer_group" in spec and (role not in PALE_LABELS | {"body", "subheading"} or not nonempty(spec["peer_group"])):
        raise ValueError(f"{where}.peer_group requires body, subheading or pale labels and a nonempty group name")
    if "allowed_changes" in spec:
        changes = spec["allowed_changes"]
        if (not isinstance(changes, list) or any(not isinstance(c, str) or c not in OBJECT_CHANGES for c in changes)
                or len(set(changes)) != len(changes) or ("add" in changes and changes != ["add"])):
            raise ValueError(f"{where}.allowed_changes needs unique supported categories, or only add")
    if "normalize_style" in spec and (
            spec["normalize_style"] is not True or not {"text_style", "fill_stroke"} & set(spec.get("allowed_changes", []))):
        raise ValueError(f"{where}.normalize_style needs explicit style authorization")
    if "node_text_role" in spec and (role != "flow_node" or spec["node_text_role"] not in ("body", "group")):
        raise ValueError(f"{where}.node_text_role must be body or group for flow_node")
    if "rule_exceptions" in spec:
        exceptions = spec["rule_exceptions"]
        fields(exceptions, set(), LAYOUT_EXCEPTIONS.keys(), f"{where}.rule_exceptions")
        for key, entry in exceptions.items():
            required = {"value", "reason", "authorization"}
            fields(entry, required, required, f"{where}.rule_exceptions.{key}")
            if role not in LAYOUT_EXCEPTIONS[key] or not all(nonempty(entry[k]) for k in ("reason", "authorization")):
                raise ValueError(f"{where}.{key} needs an applicable role and documented authorization")
            value = entry["value"]
            if key == "textbox_insets_pt":
                fields(value, set(), {"lIns", "tIns", "rIns", "bIns"}, f"{where}.{key}.value")
                values = list(value.values())
            else:
                values = [value]
            if not values or any(not number(x) or x < 0 for x in values):
                raise ValueError(f"{where}.{key} requires nonnegative point values")
    for field in ("table_header_rows", "table_filled_rows"):
        if field in spec:
            rows = spec[field]
            if role != "table" or not isinstance(rows, list) or any(type(r) is not int or r < 1 for r in rows) or len(set(rows)) != len(rows):
                raise ValueError(f"{where}.{field} must list unique positive table row numbers")
    if set(spec.get("table_filled_rows", [])) - set(spec.get("table_header_rows", [])):
        raise ValueError(f"{where}.table_filled_rows can only name registered header rows")
    if "summary_multiline" in spec and (role != "summary_label" or type(spec["summary_multiline"]) is not bool):
        raise ValueError(f"{where}.summary_multiline is a boolean for summary_label")
    if "stage_label_ids" in spec:
        ids=spec["stage_label_ids"]
        if role!="flow_arrow" or spec.get("geometry")!="rightArrow" or not isinstance(ids,list) or len(ids)!=2 or not all(type(i)==int and i>0 for i in ids) or ids[0]==ids[1]:
            raise ValueError(f"{where} needs two stage labels for a right arrow")
    if "emphasis_runs" in spec:
        base_colors = spec.get("text_rgb")
        emphasis = spec["emphasis_runs"]
        if (role not in TEXT_PROFILES or role in FIXED_LABELS or isinstance(base_colors, list)
                or isinstance(spec.get("bold"), list) or not isinstance(emphasis, list) or not emphasis):
            raise ValueError(f"{where}.emphasis_runs needs one base text style and a nonempty span list")
        for span in emphasis:
            required = {"text", "text_rgb", "bold"}
            fields(span, required, required | {"occurrence"}, f"{where} emphasis span")
            color, occurrence = span["text_rgb"], span.get("occurrence", 1)
            if (not nonempty(span["text"]) or not isinstance(color, str) or not re.fullmatch(r"#?[a-fA-F0-9]{6}", color)
                    or type(span["bold"]) is not bool or type(occurrence) is not int or occurrence < 1):
                raise ValueError(f"{where} emphasis span needs text, color, bold and a positive occurrence if specified")
    if "bullet_hang_pt" in spec and (not number(spec["bullet_hang_pt"]) or spec["bullet_hang_pt"] <= 0
                                     or spec.get("bullet") in (None, "none")):
        raise ValueError(f"{where}.bullet_hang_pt needs a positive length and a native bullet")
    if role == "heading" and ("bullet" in spec or "bullet_font" in spec) and "exception" not in spec:
        values = (spec.get("bullet", "Ø"), spec.get("bullet_font", "Wingdings"))
        if values != ("Ø", "Wingdings"):
            raise ValueError(f"{where} overrides the heading marker without a scoped exception")
    if "position_pt" in spec:
        position = spec["position_pt"]
        fields(position, set(), POSITION_KEYS, f"{where}.position_pt")
        if not position or not all(number(v) for v in position.values()):
            raise ValueError(f"{where}.position_pt requires finite x or y")
    if "arrow_ends" in spec:
        arrows = spec["arrow_ends"]
        fields(arrows, {"head", "tail"}, {"head", "tail"}, f"{where}.arrow_ends")
        if any(v not in ("none", "triangle", "stealth", "diamond", "oval", "arrow") for v in arrows.values()):
            raise ValueError(f"{where}.arrow_ends has an unknown arrow style")
    if "attachments" in spec:
        attachments = spec["attachments"]
        fields(attachments, {"start", "end"}, {"start", "end"}, f"{where}.attachments")
        if any(type(v) is not int or v < 1 for v in attachments.values()):
            raise ValueError(f"{where}.attachments requires two node IDs")
    if "baseline_runs" in spec:
        runs = spec["baseline_runs"]
        if not isinstance(runs, list):
            raise ValueError(f"{where}.baseline_runs must be an array")
        for run in runs:
            fields(run, {"text", "baseline"}, {"text", "baseline"}, f"{where}.baseline_runs")
            if not nonempty(run["text"]) or type(run["baseline"]) is not int or run["baseline"] == 0:
                raise ValueError(f"{where}.baseline_runs needs text and a nonzero integer baseline")
    if "chart_cache" in spec:
        values = spec["chart_cache"]
        if (not isinstance(values, list) or not values or
            any(not isinstance(row, list) or any(not number(v) for v in row) for row in values)):
            raise ValueError(f"{where}.chart_cache requires arrays of numeric cache values")
    if "chart_font" in spec and (role != "chart" or not nonempty(spec["chart_font"]) or "exception" not in spec):
        raise ValueError(f"{where}.chart_font requires a chart, one font family and a scoped exception")
    if role in ("left_single", "left_multiline") and (type(spec.get("title_id")) is not int or spec["title_id"] < 1):
        raise ValueError(f"{where} {role} requires the paired title_id")
    if "body_usage" in spec and (role != "body" or spec["body_usage"] not in {"independent", "procedure"}
                                  or "title_id" in spec):
        raise ValueError(f"{where}.body_usage must describe an independent body or procedure without a title_id")
    if role == "body" and "title_id" in spec and (type(spec["title_id"]) is not int or spec["title_id"] < 1):
        raise ValueError(f"{where}.title_id requires a positive body title ID")
    if "group_spacing" in spec:
        plan=spec["group_spacing"]
        if role != "divider":
            raise ValueError(f"{where}.group_spacing is for the divider role")
        if isinstance(plan, dict) and "exemption" in plan:
            fields(plan, {"exemption"}, {"exemption"}, f"{where}.group_spacing")
            if not nonempty(plan["exemption"]):
                raise ValueError(f"{where}.group_spacing.exemption requires a reason")
        else:
            keys = {"axis", "before", "after"}
            fields(plan, keys, keys, f"{where}.group_spacing")
            if plan["axis"] not in ("x", "y"):
                raise ValueError(f"{where} invalid group_spacing axis")
            groups = [plan["before"], plan["after"]]
            if any(not isinstance(g, list) or not g or any(type(k) is not int or k < 1 for k in g) for g in groups):
                raise ValueError(f"{where} requires nonempty group member ID lists")
            if set(groups[0]) & set(groups[1]):
                raise ValueError(f"{where} groups must be disjoint")
    if "visible_spacing" in spec:
        plan = spec["visible_spacing"]
        if role != "divider":
            raise ValueError(f"{where}.visible_spacing is for the divider role")
        if isinstance(plan, dict) and "exemption" in plan:
            fields(plan, {"exemption"}, {"exemption"}, f"{where}.visible_spacing")
            if not nonempty(plan["exemption"]):
                raise ValueError(f"{where}.visible_spacing.exemption requires a reason")
        else:
            keys = {"axis", "before", "after"}
            fields(plan, keys, keys, f"{where}.visible_spacing")
            if plan["axis"] not in ("x", "y") or not all(nonempty(plan[k]) for k in ("before", "after")):
                raise ValueError(f"{where}.visible_spacing requires an axis and two visible group descriptions")
            if plan["before"].strip() == plan["after"].strip():
                raise ValueError(f"{where}.visible_spacing needs two distinct groups")
    needed = {"leader": {"line_pt", "arrow_ends"}, "connector": {"line_pt", "arrow_ends", "attachments"},
              "flow_arrow": {"geometry"},
              **{label: {"height_pt"} for label in FIXED_LABELS}}
    if missing := needed.get(role, set()) - spec.keys():
        raise ValueError(f"{where} missing role properties: {', '.join(sorted(missing))}")
    overrides = {"font", "font_pt", "text_rgb", "bold", "line_spacing"}
    if role == "short_body":
        # LEGACY short_body has no fixed line spacing. Other overrides still need approval.
        overrides.discard("line_spacing")
    if ((role in TEXT_PROFILES and overrides & spec.keys()) or
        (role in {"divider", "frame"} and "line_pt" in spec)) and "exception" not in spec:
        raise ValueError(f"{where} overrides a role default without a scoped exception")


def node_kind(node, layout):
    raw = object_kind(node, layout)
    if raw != "native_title" and node.tag == "{" + NS["p"] + "}sp":
        props = node.find("p:nvSpPr/p:cNvSpPr", NS)
        if props is not None and props.get("txBox") in ("1", "true"):
            return "textbox"
    if raw == "sp":
        return "shape"
    if raw == "graphicFrame":
        graphic = node.find("a:graphic/a:graphicData", NS)
        if graphic is not None and graphic.get("uri") in {ARTIFACT_NAMESPACE[1:-1], CHART_EX_NS}:
            return "chart"
        if graphic is not None and graphic.find("a:tbl", NS) is not None:
            return "table"
    if raw == "grpSp":
        return "group"
    return raw

def indexed_nodes(root):
    tree = root.find("p:cSld/p:spTree", NS)
    nodes = [*drawing_objects(root), *tree.findall(".//p:grpSp", NS)] if tree is not None else []
    items = [(object_identity(node), node) for node in nodes]
    ids = [item.get("id") for item, _ in items if item is not None]
    if (len(ids) != len(nodes) or len(set(ids)) != len(ids)
        or any(not value or not value.isdecimal() for value in ids)):
        raise ValueError("slide objects must have distinct native IDs")
    return {int(key): node for key, node in zip(ids, nodes)}

def native_slide_layout(package, part):
    layout = next((target for kind, target, external in relationships(package, part).values()
                   if kind == "slideLayout" and not external), None)
    master = next((target for kind, target, external in relationships(package, layout).values()
                   if kind == "slideMaster" and not external), None) if layout else None
    return layout, master

