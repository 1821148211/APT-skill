"""Validate the declared scope, object roles and protected content of a delivery."""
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


TEXT_PROFILES = {
    "main_column_heading": ("main_column_heading", "blue"), "structural_output": ("structural_output", "blue"),
    "left_single": ("left_single", "ink"), "left_multiline": ("body", "ink"),
    "heading": ("heading", "blue"), "group": ("group", "blue"), "subheading": ("group", "blue"),
    "figure_title": ("group", "ink"), "local_result": ("group", "blue"),
    "body": ("body", "ink"), "short_body": ("short_body", "ink"),
    "independent_condition": ("independent_condition", "ink"),
    "caption": ("caption", "ink"), "source": ("source", "ink"),
    "result": ("result", "red"), "dark_label": ("group", "white"), "pale_label": ("group", "blue"),
    "pale_long_label": ("group", "blue"),
    "summary": ("result", "ink"), "summary_label": ("summary_label", "ink"),
}
FIXED_LABELS = {"dark_label", "pale_label", "pale_long_label", "summary_label"}
PALE_LABELS = {"pale_label", "pale_long_label"}
def source_label(citation, default="期刊"):
    """Use the cited edition. Do not reclassify a journal by a trailing archive link."""
    ref = citation.strip()
    if re.match(r'(?i)^(?:预印本|(?:https?://)?(?:www\.)?(?:arxiv|biorxiv|medrxiv|chemrxiv|ssrn)(?=[:：./\s]|$))', ref):
        return "预印本"
    if re.match(r'(?i)^(?:会议论文|会议录|(?:in\s+)?proceedings\s+of\s+[^,;。]*?\b(?:conference|symposium|workshop)\b|(?:CVPR|ICCV|ECCV|ICML|ICLR|NeurIPS|AAAI|ACL)\b)', ref):
        return "会议"
    return default


PAPER_FIELDS = ("title", "author", "journal")
PAPER_ROLES = {
    "paper_cover": "pic", "paper_summary": "shape",
    **{f"paper_{field}_label": "shape" for field in PAPER_FIELDS},
    **{f"paper_{field}": "textbox" for field in PAPER_FIELDS},
}
PAPER_OPENING_ROLES = {"header", *PAPER_ROLES}
SHAPE_LABEL_ROLES = FIXED_LABELS | {"gradient_label"} | {role for role, kind in PAPER_ROLES.items() if kind == "shape"}
BODY_FILLED_TITLES = (FIXED_LABELS - {"summary_label"}) | {"gradient_label"}
NATIVE_KINDS = {
    "header": "native_title", "header_rule": "line", "divider": "line", "frame": "outline", "leader": "line",
    "connector": "line", "flow_arrow": "shape", "chart": "chart", "table": "table",
    "picture": "pic", "group_container": "group", "shape": "shape",
    "cover_title": "cover_field", "presenter": "cover_field",
    "affiliation": "cover_field", "date": "cover_field", "cover_kicker": "cover_field",
    "gradient_label": "shape", "flow_node": "shape", **PAPER_ROLES,
}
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
    if "capsule" in spec and (spec["capsule"] is not True or role not in {"dark_label", "pale_label"}
                             or spec.get("geometry", "roundRect") != "roundRect"):
        raise ValueError(f"{where}.capsule requires a filled label role and roundRect geometry")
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


def validate_schema(contract, count):
    fields(contract, {"schema_version", "mode", "slide_count", "slides"},
           {"schema_version", "mode", "slide_count", "slides", "baseline_sha256", "template", "related_parts",
            "scenario"}, "contract")
    version = contract["schema_version"]
    if type(version) is not int or version not in {1, 2}:
        raise ValueError("contract.schema_version must be 1 or 2")
    mode = contract["mode"]
    if mode not in ("full", "sample", "revision") or type(contract["slide_count"]) is not int or count < 1:
        raise ValueError("contract needs a supported mode and an integer slide count")
    if contract["slide_count"] != count:
        raise ValueError(f"contract expected {contract['slide_count']} slides, found {count}")
    if mode == "revision":
        if "template" in contract or not digest(contract.get("baseline_sha256")):
            raise ValueError("revision requires a bound baseline_sha256")
        related = contract.get("related_parts", {})
        if not isinstance(related, dict) or any(
            not REVISION_RESOURCE.fullmatch(name) or posixpath.normpath(name) != name
            or (value is not None and not digest(value)) for name, value in related.items()
        ):
            raise ValueError("revision related_parts must name permitted resources with an expected digest or null")
    else:
        if "baseline_sha256" in contract or "related_parts" in contract:
            raise ValueError("full and sample modes use template fingerprints")
        template = contract.get("template")
        fields(template, {"layouts", "masters"}, {"layouts", "masters", "parts", "family"}, "contract.template")
        if "family" in template and (template["family"]!="portable" or version!=2 or contract.get("scenario")!="other"):
            raise ValueError("portable requires a v2 new deck with scenario other")
        for key in ("layouts", "masters"):
            if (not isinstance(template[key], list) or not template[key] or
                not all(digest(v) for v in template[key])):
                raise ValueError(f"contract.template.{key} requires SHA-256 fingerprints")
        if ("parts" in template and (not isinstance(template["parts"], dict) or
                                     not all(nonempty(p) and digest(h) for p, h in template["parts"].items()))):
            raise ValueError("contract.template.parts requires part names mapped to SHA-256")
    scenario = contract.get("scenario")
    if ("scenario" in contract and scenario not in ("single_paper", "research", "other")
            or (version == 2 and mode == "full" and scenario is None)):
        raise ValueError("version 2 full decks require scenario: single_paper, research or other")
    portable = contract.get("template",{}).get("family")=="portable"
    slides = contract["slides"]
    expected = {str(page) for page in range(1, count + 1)}
    if (not isinstance(slides, dict) or not slides or set(slides) - expected or
        (mode != "revision" and set(slides) != expected)):
        raise ValueError("contract.slides must declare valid page numbers and cover every page for new work")
    for page, slide in slides.items():
        required = {"objects"} if mode == "revision" else {"objects", "page_role"}
        optional = {"filled_header_tables", "gaps", "removed_shape_ids", "page_role"} if mode == "revision" else {
            "filled_header_tables", "gaps", "claims", "backup_purpose", "page_purpose", "structure", "targets", "omit_heading", "unit_digest"
        }
        fields(slide, required, required | optional, f"slide {page}")
        page_role = slide.get("page_role")
        if slide.get('structure')=='shared' and 'unit_digest' not in slide:
            raise ValueError('共题双栏需要 compose(..., shared_title=...) 绑定同一任务的两组成员')
        if 'unit_digest' in slide and (page_role!='body' or not isinstance(slide['unit_digest'],str)
                                     or not re.fullmatch('[0-9a-f]{64}',slide['unit_digest'])):
            raise ValueError('Invalid native unit digest')
        valid_roles = (None, "paper_opening") if mode == "revision" else ("cover", "body", "section", "paper_opening", "starter", "closing")
        if page_role not in valid_roles:
            raise ValueError(f"slide {page} has invalid page_role")
        if page_role == "starter" and mode != "sample":
            raise ValueError(f"slide {page} starter is only valid for a sample")
        if page_role == "paper_opening" and page not in ({"2"} if mode == "full" else {"1", "2"}):
            raise ValueError(f"slide {page} paper_opening must be the first body page")
        objects = slide["objects"]
        removed = slide.get("removed_shape_ids", [])
        if (not isinstance(removed, list) or any(type(k) is not int or k < 1 for k in removed)
            or len(set(removed)) != len(removed)):
            raise ValueError(f"slide {page} has invalid removed_shape_ids")
        if page_role == 'closing' and (page != str(count) or objects != []):
            raise ValueError('Native closing must be the last page with objects: []')
        if not isinstance(objects, list) or not (objects or removed or page_role == 'closing'):
            raise ValueError(f"slide {page} requires at least one declared object")
        for i, spec in enumerate(objects, 1):
            validate_role(spec, f"slide {page} object {i}")
            if (version == 2 and spec["role"] == "table" and "table_header_rows" not in spec
                    and (mode != "revision" or spec.get("allowed_changes") == ["add"])):
                raise ValueError(f"slide {page} new tables require table_header_rows, or [] for no header")
            if "allowed_changes" in spec and (mode != "revision" or version != 2):
                raise ValueError(f"slide {page} allowed_changes requires version 2 revision mode")
        if "backup_purpose" in slide and (page_role not in {"body", "section"} or not nonempty(slide["backup_purpose"])):
            raise ValueError(f"slide {page}.backup_purpose requires a purpose for a body or section backup")
        if "targets" in slide:
            if page_role!="body" or not isinstance(slide["targets"],list) or not slide["targets"]:
                raise ValueError("targets requires a body and visible figure references")
            for target in slide["targets"]:
                keys={"badge","title","line","picture"}
                if (not isinstance(target,dict) or set(target)!=keys|{"u","v","detail"}
                    or not all(type(target[k]) is int and target[k]>0 for k in keys)
                    or not nonempty(target["detail"])
                    or not all(type(target[k]) in (int,float) and 0<=target[k]<=1 for k in ("u","v"))):
                    raise ValueError("use point_to for a complete normalized reference")
        claims = slide.get("claims")
        if "page_purpose" in slide:
            purpose = slide["page_purpose"]
            if (version != 2 or page_role != "body" or "backup_purpose" in slide or
                    purpose not in ("finding", "context", "method", "plan")):
                raise ValueError(f"slide {page}.page_purpose requires a v2 main body page and finding/context/method/plan")
            if purpose == "finding" and claims is None:
                raise ValueError(f"slide {page} finding requires a claims list")
        if mode == "full" and version == 2 and page_role == "body" and claims is None:
            raise ValueError(f"slide {page} must declare claims, or [] for a methods/context page")
        if claims is not None:
            if page_role != "body" or not isinstance(claims, list):
                raise ValueError(f"slide {page}.claims applies to body pages")
            for claim in claims:
                required_claim = {"claim_id", "evidence_ids", "source"}
                fields(claim, required_claim, required_claim, f"slide {page} claim")
                ids = claim["evidence_ids"]
                if (type(claim["claim_id"]) is not int or claim["claim_id"] < 1
                        or not isinstance(ids, list) or not ids or any(type(i) is not int or i < 1 for i in ids)
                        or claim["claim_id"] in ids or not nonempty(claim["source"])):
                    raise ValueError(f"slide {page} claim needs a distinct set of evidence object IDs and a source")
        roles = [item["role"] for item in objects]
        if "omit_heading" in slide and (slide["omit_heading"] is not True or version != 2
                or page_role != "body" or "heading" in roles or roles.count("header") != 1):
            raise ValueError("omit_heading requires one body header and no heading")
        if portable:
            if mode=="full" and page=="1":
                if (page_role!="cover" or len(roles)!=len(set(roles)) or "cover_title" not in roles
                        or set(roles)-COVER_FIELDS-{"cover_kicker"}):
                    raise ValueError("portable deck requires an editable title on page 1")
            elif (page_role!="body" or roles.count("header_rule")!=1 or roles.count("header")!=1
                  or set(roles) & (COVER_FIELDS | {"cover_kicker"}) or not slide.get("page_purpose")):
                raise ValueError(f"portable slide {page} requires a body, purpose, header and rule")
        elif "header_rule" in roles:
            raise ValueError("header_rule is reserved for the portable header")
        if page_role in {"section", "starter"} and roles != ["header"]:
            raise ValueError(f"slide {page} {page_role} must contain only the native header")
        if version == 2 and page_role == "body" and not set(roles) - {
                "header", "header_rule", "heading", "source", "divider", "frame", "shape", "group_container"}:
            raise ValueError(f"slide {page} body requires content below the heading")
        if page_role == "paper_opening":
            if set(roles) != PAPER_OPENING_ROLES or len(roles) != len(PAPER_OPENING_ROLES):
                raise ValueError(f"slide {page} paper_opening needs exactly one of each opening role")
            allowed = {"role", "name", "shape_id", "text"}
            if mode == "revision":
                allowed.add("allowed_changes")
            if any(set(item) - allowed for item in objects):
                raise ValueError(f"slide {page} paper_opening styles and geometry come from the profile")
        elif set(roles) & PAPER_ROLES.keys():
            raise ValueError(f"slide {page} uses opening roles outside a paper_opening page")
        headers = slide.get("filled_header_tables", [])
        if not isinstance(headers, list) or any(type(k) is not int or k < 1 for k in headers):
            raise ValueError(f"slide {page} has invalid filled_header_tables")
        gaps = slide.get("gaps", [])
        if not isinstance(gaps, list):
            raise ValueError(f"slide {page}.gaps must be an array")
        for gap in gaps:
            keys = {"above", "below", "min_pt", "max_pt"}
            fields(gap, keys, keys, f"slide {page} gap")
            if (any(type(gap[k]) is not int or gap[k] < 1 for k in ("above", "below")) or
                any(not number(gap[k]) for k in ("min_pt", "max_pt")) or gap["min_pt"] > gap["max_pt"]):
                raise ValueError(f"slide {page} has an invalid gap")
    if mode == "full" and slides["1"]["page_role"] != "cover":
        raise ValueError("full deck requires an editable cover on page 1")
    openings = [page for page, spec in slides.items() if spec.get("page_role") == "paper_opening"]
    if len(openings) > 1 or (openings == ["2"] and mode == "sample" and slides["1"]["page_role"] != "cover"):
        raise ValueError("paper_opening may appear only once, before regular body pages")
    if mode == "full" and not any(s["page_role"] == "body" for s in slides.values()):
        raise ValueError("full decks require at least one body page")
    if mode == "full" and scenario == "single_paper" and openings != ["2"]:
        raise ValueError("a complete single-paper deck requires paper_opening on slide 2")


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


def read_role(spec, profile):
    role = spec["role"]
    if role not in TEXT_PROFILES:
        defaults = {"divider": {"line_pt": profile["blue_body"]["ordinary_divider_pt"]},
                    "frame": {"line_pt": profile["blue_body"]["ordinary_frame_pt"]}}
        return NATIVE_KINDS[role], {**defaults.get(role, {}), **spec}
    name, color = TEXT_PROFILES[role]
    style = profile["text"][name]
    expected = {"font": profile["font"], "font_pt": style["pt"], "bold": style["bold"],
                "text_rgb": profile["colors"][color], "line_spacing": style["line_spacing"]}
    if style["line_spacing"] is None:
        expected.pop("line_spacing")
    if role == "pale_long_label":
        expected["geometry"] = "rect"
    if role in {"heading", "subheading"}:
        expected.update(bullet=profile["blue_body"]["heading_bullet"],
                        bullet_font=profile["blue_body"]["heading_bullet_font"])
    kind = "shape" if role in FIXED_LABELS else "textbox"
    expected.update(spec)
    if expected.get("bullet") == "none":
        expected.pop("bullet_font", None)
    return kind, expected


def text_paragraphs(node):
    return [p for p in node.findall("p:txBody/a:p", NS)
            if any((t.text or "").strip() for t in p.findall(".//a:t", NS))]


def text_runs(node):
    for paragraph in text_paragraphs(node):
        for run in paragraph:
            value = run.find("a:t", NS)
            if value is not None and (value.text or "").strip():
                yield value.text, run.find("a:rPr", NS), paragraph.find("a:pPr/a:defRPr", NS)


def read_attr(props, default, name, fallback):
    return next((x.get(name) for x in (props, default) if x is not None and name in x.attrib), fallback)


def run_styles(node):
    return [(text, color, read_attr(props, default, "b", "0") in {"1", "true"})
            for (text, props, default), color in zip(text_runs(node), explicit_text_colors(node))]


def check_emphasis(node, expected, loc, check_other_text=True):
    runs = run_styles(node)
    spans = expected.get("emphasis_runs")
    if spans is None:
        # Legacy arrays describe the style palette. Only equal-length paired
        # arrays also constrain first-use order. Exact anchors use emphasis_runs.
        colors, bold = expected.get("text_rgb"), expected.get("bold")
        if isinstance(colors, list) and isinstance(bold, list) and len(colors) == len(bold) and len(colors) > 1:
            pairs = list(dict.fromkeys((rgb.removeprefix("#").upper(), weight) for rgb, weight in zip(colors, bold)))
            actual = list(dict.fromkeys((rgb, weight) for _, rgb, weight in runs))
            if actual != pairs:
                yield {"kind": "strict_emphasis_style_order", "expected": pairs, "actual": actual, **loc}
        return

    text = object_text(node)
    base = (expected["text_rgb"].removeprefix("#").upper(), expected["bold"]) if check_other_text else None
    styles = [base] * len(text)
    occupied = set()
    for span in spans:
        hits = list(re.finditer(re.escape(span["text"]), text))
        occurrence = span.get("occurrence", 1)
        if len(hits) < occurrence or (len(hits) != 1 and "occurrence" not in span):
            yield {"kind": "strict_emphasis_anchor", "text": span["text"], "matches": len(hits), **loc}
            return
        start, end = hits[occurrence - 1].span()
        if occupied.intersection(range(start, end)):
            yield {"kind": "strict_emphasis_overlap", "text": span["text"], **loc}
            return
        occupied.update(range(start, end))
        style = (span["text_rgb"].removeprefix("#").upper(), span["bold"])
        styles[start:end] = [style] * (end - start)
    end = 0
    for content, rgb, bold in runs:
        start = text.index(content, end)
        end = start + len(content)
        if any(styles[i] is not None and styles[i] != (rgb, bold)
               for i in range(start, end) if not text[i].isspace()):
            yield {"kind": "strict_emphasis_run_style", "text": content, **loc}


def chart_root(package, part, node):
    ref = node.find(".//c:chart", CHART_NS)
    relation = relationships(package, part).get(ref.get("{" + NS["r"] + "}id")) if ref is not None else None
    if not relation or relation[2] or relation[1] not in package.namelist():
        return None
    return ET.fromstring(package.read(relation[1]))


def chart_caches(chart):
    if chart is None:
        return None
    return [[float(p.text) for p in series.findall(".//c:pt/c:v", CHART_NS)]
            for series in chart.findall(".//c:numCache", CHART_NS)]


def prop_of(node):
    return node.find("p:spPr/a:xfrm", NS)


def straight_divider(node):
    if node_kind(node, None) != "line":
        return False
    properties = node.find("p:spPr", NS)
    geometry = properties.find("a:prstGeom", NS) if properties is not None else None
    return geometry is not None and geometry.get("prst") in {"line", "straightConnector1"}


def hidden_stroke(node):
    stroke = node.find("p:spPr/a:ln", NS)
    if stroke is None:
        return False
    return (stroke.get("w") == "0" or stroke.find("a:noFill", NS) is not None
            or any(alpha.get("val") == "0" for alpha in stroke.findall("a:solidFill/*/a:alpha", NS)))


def horizontal_gradient(node, color):
    gradient = node.find("p:spPr/a:gradFill", NS)
    if gradient is None or box_pt(node) is None:
        return False
    linear = gradient.find("a:lin", NS)
    if linear is None or linear.get("ang") not in {"0", "10800000"}:
        return False
    stops = {}
    reverse = linear.get("ang") == "10800000"
    for stop in gradient.findall("a:gsLst/a:gs", NS):
        srgb = stop.find("a:srgbClr", NS)
        if srgb is None or len(stop) != 1 or srgb.get("val", "").upper() != color:
            return False
        opacity = srgb.find("a:alpha", NS)
        if len(srgb) != (0 if opacity is None else 1):
            return False
        pos = int(stop.get("pos", "-1"))
        alpha = int(opacity.get("val", "-1")) if opacity is not None else 100000
        if not (0 <= pos <= 100000 and 0 <= alpha <= 100000) or pos in stops:
            return False
        stops[pos] = alpha
    values = [stops[key] for key in sorted(stops, reverse=reverse)]
    return (stops.keys() >= {0, 100000} and values[0] == 100000 and values[-1] == 0
            and all(a >= b for a, b in zip(values, values[1:])))


def box_pt(node):
    transform = prop_of(node)
    if transform is None:
        transform=node.find("p:xfrm",NS)
    if transform is None:
        transform=node.find("p:grpSpPr/a:xfrm",NS)
    if transform is None or any(transform.get(name, "0") not in {"0", "false"} for name in ("rot", "flipH", "flipV")):
        return None
    offset, extent = transform.find("a:off", NS), transform.find("a:ext", NS)
    if offset is None or extent is None:
        return None
    return tuple(int(item.get(key)) / EMU_PER_PT for item, key in
                 ((offset, "x"), (offset, "y"), (extent, "cx"), (extent, "cy")))


def check_summary_height(node, spec, profile, loc):
    box = box_pt(node)
    height = box[3] if box else None
    one_line_height = profile["blue_body"]["single_line_summary_label_pt"]
    multiline = (spec.get("summary_multiline", False) or len(text_paragraphs(node)) > 1
                 or node.find("p:txBody/a:p/a:br", NS) is not None)
    if multiline:
        valid = height is not None and height > one_line_height + 0.25
    else:
        valid = height is not None and abs(height - one_line_height) <= 0.25
    if not valid:
        yield {"kind": "strict_summary_height", "single_line_height_pt": one_line_height,
               "actual_height_pt": height, "multiline": multiline, **loc}
    if not hidden_stroke(node):
        yield {"kind": "strict_summary_outline", **loc}


def check_table_text(paragraph, text_style, font, loc):
    default = paragraph.find("a:pPr/a:defRPr", NS)
    for run in paragraph:
        if not (run.findtext("a:t", "", NS) or "").strip():
            continue
        props = run.find("a:rPr", NS)
        size = read_attr(props, default, "sz", None)
        if size is None or int(size) != round(text_style["pt"] * 100):
            yield {"kind": "strict_table_text_pt", "expected": text_style["pt"], "encoded": size, **loc}
        if text_style["bold"] and read_attr(props, default, "b", "0") not in ("1", "true"):
            yield {"kind": "strict_table_header_bold", **loc}
        for script, expected_face in font.items():
            face = next((element.get("typeface") for attr in (props, default)
                         if attr is not None and (element := attr.find(f"a:{script}", NS)) is not None), None)
            if family_name(face) != family_name(expected_face):
                yield {"kind": "strict_table_text_font", "script": script, "expected": expected_face, "actual": face, **loc}


def layout_value(spec, key, default):
    return spec.get("rule_exceptions", {}).get(key, {}).get("value", default)


def extra_checks(package, part, node, layout, spec, profile, loc, new_page=False, version=1, old=None):
    kind, expected = read_role(spec, profile)
    preserved = version == 2 and old is not None and not spec.get("normalize_style")
    old_kind = node_kind(old, layout) if old is not None else None
    if preserved:
        kind = old_kind
        expected = dict(spec)
    actual = node_kind(node, layout)
    changes = spec.get("allowed_changes", [])
    if version == 2:
        if spec["role"] == "frame":
            kind = "outline"
        elif spec["role"] not in COVER_FIELDS | {"cover_kicker"} and (
                actual == "outline" and (not preserved or "fill_stroke" in changes or old_kind != actual)
                or old_kind == "outline" and "fill_stroke" in changes):
            if not spec.get("outline_usage"):
                yield {"kind": "strict_outline_role_required", **loc}
            elif actual == "outline":
                kind = "outline"
    # The prescribed original cover includes transparent native rectangle fields.
    if actual != kind and not (kind == "cover_field" and actual in {"shape", "outline", "textbox", "native_title"}):
        yield {"kind": "strict_object_kind", "expected": kind, "actual": actual, **loc}
    paragraphs = text_paragraphs(node)
    if spec["role"] == "left_multiline" and not preserved:
        if len(paragraphs) < 2 or paragraphs[0].find("a:br", NS) is not None:
            yield {"kind": "invalid_left_multiline_paragraphs", **loc}
        first_spacing = profile["text"]["left_single"]["line_spacing"]
        remaining_spacing = profile["text"]["body"]["line_spacing"]
        expected["line_spacing"] = [first_spacing] + [remaining_spacing] * (len(paragraphs) - 1)
    if (kind in {"cover_field", "textbox"} or spec["role"] in FIXED_LABELS | {"header", "gradient_label", "flow_node"}) and not paragraphs and spec['role'] != 'affiliation':
        yield {"kind": "strict_missing_text", **loc}
    if spec["role"] == "shape" and paragraphs:
        yield {"kind": "strict_unclassified_shape_text", **loc}
    custom_source_anchor = "source_bottom_pt" in spec.get("rule_exceptions", {})
    if spec["role"] == "source" and (custom_source_anchor or not preserved or box_pt(node) != box_pt(old)):
        size = ET.fromstring(package.read("ppt/presentation.xml")).find("p:sldSz", NS)
        page_bottom = int(size.get("cy")) / EMU_PER_PT if size is not None else None
        box = box_pt(node)
        expected_bottom = layout_value(spec, "source_bottom_pt", page_bottom)
        if (box is None or page_bottom is None or not 0 < expected_bottom <= page_bottom
                or abs(expected_bottom - box[1] - box[3]) > 0.25):
            issue = "footer_not_at_declared_baseline" if custom_source_anchor else "footer_not_at_slide_bottom"
            yield {"kind": issue, **loc}
    if spec["role"] == "divider" and actual == "line" and not straight_divider(node):
        yield {"kind": "strict_divider_not_straight", **loc}
    if spec["role"] in {"divider", "frame"} and hidden_stroke(node):
        yield {"kind": "strict_invisible_stroke", **loc}
    generic = {key: value for key, value in expected.items()
               if key not in {"bullet", "bullet_font", "bold", "visible_spacing"}
               and not (key == "line_spacing" and isinstance(value, list))}
    if "emphasis_runs" in spec:
        generic.pop("text_rgb", None)
    if spec["role"] == "gradient_label" and not preserved:
        style = profile["text"]["group"]
        generic.update(font=profile["font"], text_rgb=profile["colors"]["white"],
                       font_pt=style["pt"], line_spacing=style["line_spacing"])
        expected["bold"] = style["bold"]
        if not horizontal_gradient(node, profile["colors"]["blue"]):
            yield {"kind": "strict_gradient_fill", **loc}
    if spec["role"] == "flow_node" and not preserved:
        generic.setdefault("font", profile["font"])
        style = profile["text"][spec.get("node_text_role", "body")]
        generic.setdefault("font_pt", style["pt"])
        generic.setdefault("line_spacing", 1.0)
        expected.setdefault("bold", style["bold"])
    if spec['role'] in COVER_FIELDS and paragraphs and not preserved:
        generic['font'] = profile['font']
    yield from inspect_object(generic, node, layout, loc)
    if preserved and "emphasis_runs" in spec:
        # Match named spans without inferring a uniform default for retained text.
        yield from check_emphasis(node, expected, loc, check_other_text=False)
    else:
        yield from check_emphasis(node, expected, loc)
    body = node.find("p:txBody/a:bodyPr", NS)
    if kind == "textbox" and (not preserved or spec.get("native_textbox")):
        if (body is None or body.get("wrap", "square") != "square" or body.get("anchor", "t") != "t"
            or body.find("a:spAutoFit", NS) is None):
            yield {"kind": "strict_textbox_autogrow", **loc}
    new_textbox = (new_page or spec.get("allowed_changes") == ["add"]) and kind == "textbox"
    if (spec.get("native_textbox") or (new_textbox and spec["role"] not in PAPER_ROLES)
            or "textbox_insets_pt" in spec.get("rule_exceptions", {})) and body is not None:
        defaults = profile["blue_body"]["native_textbox_insets_pt"]
        insets = {**defaults, **layout_value(spec, "textbox_insets_pt", {})}
        for key, expected_pt in insets.items():
            emu = round(expected_pt * EMU_PER_PT)
            if abs(int(body.get(key, round(defaults[key] * EMU_PER_PT))) - emu) > EMU_PER_PT / 4:
                yield {"kind": "strict_native_textbox_inset", "side": key, "expected_pt": expected_pt, **loc}
    if spec.get("capsule") or (spec['role'] == 'pale_label' and not preserved):
        rounded = node.find("p:spPr/a:prstGeom", NS)
        adjustment = rounded.find("a:avLst/a:gd[@name='adj']", NS) if rounded is not None else None
        extent = box_pt(node)
        if (rounded is None or rounded.get("prst") != "roundRect" or extent is None or extent[2] <= extent[3]
                or adjustment is None or adjustment.get("fmla", "").split() != ["val", "50000"]):
            yield {"kind": "strict_capsule_geometry", **loc}
    if spec["role"] in FIXED_LABELS and not preserved:
        if (version==2 and spec['role'] in {'dark_label','pale_label','pale_long_label'}
                and node.find('p:spPr/a:ln',NS) is not None and not hidden_stroke(node)
                and node.find('p:spPr/a:ln/a:solidFill',NS) is not None):
            yield {"kind":"strict_label_outline", **loc}
        if (body is None or body.get("anchor") != "ctr" or body.get("wrap", "square") != "square"
            or body.find("a:noAutofit", NS) is None or any(
                p.find("a:pPr", NS) is None or p.find("a:pPr", NS).get("algn") != "ctr" for p in paragraphs)):
            yield {"kind": "strict_fixed_label", **loc}
        if node.find("p:spPr/a:solidFill", NS) is None:
            yield {"kind": "strict_missing_label_fill", **loc}
    if spec["role"] in {"gradient_label", "flow_node"} and not preserved and (
            body is None or body.find("a:noAutofit", NS) is None
            or body.get("anchor") != "ctr"
            or spec["role"] == "flow_node" and any(
                p.find("a:pPr", NS) is None or p.find("a:pPr", NS).get("algn") != "ctr" for p in paragraphs)):
        yield {"kind": "strict_fixed_label", **loc}
    if spec["role"] == "pale_long_label" and not preserved and body is not None:
        inset_pairs = (("lIns", "rIns", 91440), ("tIns", "bIns", 45720))
        if any(abs(int(body.get(a, default)) - int(body.get(b, default))) > EMU_PER_PT / 4
               for a, b, default in inset_pairs):
            yield {"kind": "strict_pale_long_label_asymmetric_insets", **loc}
    if spec["role"] in profile.get("label_fills", {}) and not preserved:
        color = node.find("p:spPr/a:solidFill/a:srgbClr", NS)
        expected_fill = profile["colors"][profile["label_fills"][spec["role"]]]
        if color is None or color.get("val", "").upper() != expected_fill or len(color):
            yield {"kind": "label_fill_unverified_or_wrong", "expected": expected_fill, **loc}
    if spec["role"] == "summary_label" and (not preserved or spec.get("summary_multiline")):
        yield from check_summary_height(node, spec, profile, loc)
    if spec["role"] in ("source","caption","summary_label") and not preserved:
        for text,props,default in text_runs(node):
            paint = next((pr.find("a:solidFill/a:srgbClr", NS) for pr in (props,default)
                          if pr is not None and pr.find("a:solidFill",NS) is not None), None)
            if paint is None or paint.get("val","").upper() not in profile["colors"].values() or len(paint):
                yield {"kind":"structure_color_wrong_or_unverified","text":text,**loc}
    stroke = spec.get("stroke_rgb", "").lstrip("#").upper()
    if spec["role"] == "frame" and (not preserved or "fill_stroke" in changes):
        required_stroke = profile["colors"]["divider"]
        if stroke and stroke != required_stroke:
            yield {"kind": "strict_frame_stroke_declaration", "expected": required_stroke, "actual": stroke, **loc}
        stroke = required_stroke
    elif spec["role"] == "divider" and not preserved:
        stroke = profile["colors"]["divider"]
    if stroke:
        line = node.find("p:spPr/a:ln",NS)
        paint = line.find("a:solidFill/a:srgbClr",NS) if line is not None else None
        dash = line.find("a:prstDash",NS) if line is not None else None
        if (paint is None or paint.get("val","").upper()!=stroke or len(paint)
                or dash is not None and dash.get("val")!="solid" or line.find("a:custDash",NS) is not None):
            kind = "divider_color_or_stroke_unverified" if spec["role"] == "divider" else "frame_color_or_stroke_unverified"
            yield {"kind": kind, "expected": stroke, **loc}
    if spec["role"] == "table" and (not preserved or "table_header_rows" in spec):
        rows = node.findall(".//a:tbl/a:tr", NS)
        headers = spec.get("table_header_rows")
        if headers is not None and any(row > len(rows) for row in headers):
            yield {"kind": "strict_table_header_row_missing", **loc}
        for row, tr in enumerate(rows, 1):
            for col,cell in enumerate(tr.findall("a:tc",NS),1):
                if cell.get("hMerge") in ("1","true") or cell.get("vMerge") in ("1","true"):
                    continue
                tc=cell.find("a:tcPr",NS)
                if tc is None or tc.get("anchor")!="ctr":
                    yield {"kind":"cell_vertical_alignment_wrong_or_unverified","row":row,"col":col,**loc}
                for paragraph in cell.findall("a:txBody/a:p",NS):
                    pp=paragraph.find("a:pPr",NS)
                    if pp is None or pp.get("algn")!="ctr":
                        yield {"kind":"cell_horizontal_alignment_wrong_or_unverified","row":row,"col":col,**loc}
                    if headers is not None:
                        style = profile["text"]["group" if row in headers else "body"]
                        yield from check_table_text(paragraph, style, profile["font"], {"row": row, "col": col, **loc})
    if "bold" in expected and "emphasis_runs" not in spec:
        actual_bold = {read_attr(props, default, "b", "0") in {"1", "true"}
                       for _, props, default in text_runs(node)}
        values = expected["bold"] if isinstance(expected["bold"], list) else [expected["bold"]]
        if actual_bold != set(values):
            yield {"kind": "strict_text_bold", "expected": expected["bold"], **loc}
    for key, path, attr in (("bullet", "a:buChar", "char"), ("bullet_font", "a:buFont", "typeface")):
        if key in expected:
            if key == "bullet" and expected[key] == "none":
                if not paragraphs or any(p.find("a:pPr/a:buNone", NS) is None for p in paragraphs):
                    yield {"kind": "strict_bullet", "expected": "explicit buNone", **loc}
                continue
            entries = [p.find(f"a:pPr/{path}", NS) for p in paragraphs]
            if not entries or any(e is None or e.get(attr) != expected[key] for e in entries):
                yield {"kind": f"strict_{key}", "expected": expected[key], **loc}
    if "bullet_hang_pt" in spec:
        hang = round(spec["bullet_hang_pt"] * EMU_PER_PT)
        props = [p.find("a:pPr", NS) for p in paragraphs]
        if not props or any(p is None or p.get("marL") != str(hang) or p.get("indent") != str(-hang) for p in props):
            yield {"kind": "strict_bullet_hang", "expected_pt": spec["bullet_hang_pt"], **loc}
    if isinstance(expected.get("line_spacing"), list):
        values = [p.find("a:pPr/a:lnSpc/a:spcPct", NS) for p in paragraphs]
        if [int(x.get("val")) / 100000 if x is not None else None for x in values] != expected["line_spacing"]:
            yield {"kind": "role_line_spacing", "expected": expected["line_spacing"], **loc}
    if kind in {"textbox", "shape", "cover_field"}:
        baseline = [{"text": t, "baseline": int(read_attr(p, d, "baseline", "0"))}
                    for t, p, d in text_runs(node) if int(read_attr(p, d, "baseline", "0"))]
        if (not preserved or "baseline_runs" in spec) and baseline != spec.get("baseline_runs", []):
            yield {"kind": "strict_baseline_runs", "expected": spec.get("baseline_runs", []), "actual": baseline, **loc}
        if paragraphs and re.search(r"[⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻₀-₉₊₋]", "\n".join(t for t, _, _ in text_runs(node))):
            yield {"kind": "strict_unicode_script_character", **loc}
    if "arrow_ends" in spec:
        actual = {end: node.find(f"p:spPr/a:ln/a:{end}End", NS) for end in ("head", "tail")}
        if {k: v.get("type", "none") if v is not None else "none" for k, v in actual.items()} != spec["arrow_ends"]:
            yield {"kind": "strict_arrow_ends", **loc}
    if "geometry" in expected:
        geometry = node.find("p:spPr/a:prstGeom", NS)
        if geometry is None or geometry.get("prst") != expected["geometry"]:
            yield {"kind": "strict_geometry", **loc}
    if "attachments" in spec:
        refs = {end: node.find(f"p:nvCxnSpPr/p:cNvCxnSpPr/a:{code}Cxn", NS)
                for end, code in (("start", "st"), ("end", "end"))}
        if {end: int(ref.get("id")) if ref is not None else None for end, ref in refs.items()} != spec["attachments"]:
            yield {"kind": "strict_connector_attachments", **loc}
    if "width_pt" in spec:
        extent = node.find("p:spPr/a:xfrm/a:ext", NS)
        if extent is None or abs(int(extent.get("cx")) / EMU_PER_PT - spec["width_pt"]) > 0.25:
            yield {"kind": "strict_width", **loc}
    extended_chart = node.find(f".//{{{CHART_EX_NS}}}chart") is not None
    if spec["role"] == "chart" and not extended_chart and "chart_cache" not in spec:
        yield {"kind": "strict_chart_cache_unregistered", **loc}
    if "chart_cache" in spec and not extended_chart:
        chart = chart_root(package, part, node)
        if spec["chart_cache"] != chart_caches(chart):
            yield {"kind": "strict_chart_cache", **loc}
        if chart is not None:
            from audit_native_content import chart_label_fonts, chart_label_sizes
            chart_profile = profile["text"]["chart"]
            allowed = {chart_profile["pt"], *chart_profile["alternates_pt"]}
            sizes = set(chart_label_sizes(chart))
            invalid = sizes - allowed
            if invalid:
                yield {"kind": "chart_encoded_font_outside_profile", "sizes_pt": sorted(invalid),
                       "allowed_pt": sorted(allowed), **loc}
            if version == 2 and (new_page or spec.get("allowed_changes") == ["add"]):
                if not sizes:
                    yield {"kind": "chart_font_unverified", **loc}
                fonts = chart_label_fonts(chart)
                expected_fonts = profile["font"]
                if "chart_font" in spec:
                    expected_fonts = dict.fromkeys(expected_fonts, spec["chart_font"])
                if not fonts or any(any(family_name(faces.get(script)) != family_name(face)
                                        for script, face in expected_fonts.items()) for faces in fonts):
                    yield {"kind": "strict_chart_typefaces", "expected": expected_fonts, **loc}
                rel_id = node.find(".//c:chart", CHART_NS).get("{" + NS["r"] + "}id")
                chart_part = relationships(package, part)[rel_id][1]
                linked = relationships(package, chart_part)
                workbooks = [linked.get(item.get("{" + NS["r"] + "}id"))
                             for item in chart.findall(".//c:externalData", CHART_NS)]
                if not workbooks or any(not rel or rel[0] != "package" or rel[2]
                                        or rel[1] not in package.namelist() for rel in workbooks):
                    yield {"kind": "chart_embedded_workbook_unverified", **loc}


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


def check_gap(gap, nodes, number):
    edges = []
    for ref in (gap["above"], gap["below"]):
        prop = prop_of(nodes[ref]) if ref in nodes else None
        offset = prop.find("a:off", NS) if prop is not None else None
        extent = prop.find("a:ext", NS) if prop is not None else None
        if offset is None or extent is None or prop.get("rot", "0") != "0":
            return {"kind": "strict_gap_unmeasurable", "slide": number, **gap}
        edges.append((int(offset.get("y")), int(extent.get("cy"))))
    actual = (edges[1][0] - sum(edges[0])) / EMU_PER_PT
    if not gap["min_pt"] <= actual <= gap["max_pt"]:
        return {"kind": "strict_gap", "slide": number, "actual": actual, **gap}
    return None


def strip_shapes(root):
    # Compare slide-level properties and keep object stacking order in a separate check.
    tree = root.find("p:cSld/p:spTree", NS)
    if tree is not None:
        for child in list(tree):
            if child.tag.rsplit("}", 1)[-1] in SHAPE_TAGS:
                tree.remove(child)
    return ET.tostring(root)


def paper_bullet_matches(paragraph, field, value_style):
    props = paragraph.find("a:pPr", NS)
    if props is None:
        return False
    marker = props.find("a:buChar", NS)
    if field is None:
        return marker is None
    font = props.find("a:buFont", NS)
    indent = str(round(field["hanging_pt"] * EMU_PER_PT))
    return (marker is not None and marker.get("char") == value_style["bullet"]
            and font is not None and font.get("typeface") == value_style["bullet_font"]
            and props.get("marL") == indent and props.get("indent") == "-" + indent)


def paper_image(package, part, shape):
    blip = shape.find('p:blipFill/a:blip', NS)
    if blip is None:
        return None
    ref = blip.get('{' + NS['r'] + '}embed')
    relation = relationships(package, part).get(ref)
    if relation is None or relation[0] != 'image' or relation[2] or relation[1] not in package.namelist():
        return None
    return package.read(relation[1])


def check_paper_opening(package, part, nodes, matched, profile, loc):
    from template_guard import donor, objects, presentation_slide_parts

    opening = profile["paper_opening"]
    if set(matched.values()) != PAPER_OPENING_ROLES or len(matched) != len(PAPER_OPENING_ROLES):
        yield {"kind": "strict_paper_opening_objects", **loc}
        return
    ids = {role: key for key, role in matched.items()}
    with donor('paper_opening') as baseline:
        baseline_part = presentation_slide_parts(baseline)[1]
        root = ET.fromstring(baseline.read(baseline_part))
        original = {object_identity(node).get('name'): node for node in objects(root)}
        cover_name = opening['native_objects']['paper_cover']
        placeholder = paper_image(baseline, baseline_part, original[cover_name])
    for role, key in ids.items():
        identity = object_identity(nodes[key])
        expected_name = opening['native_objects'][role]
        if identity.get('name') != expected_name or identity.get('id') != object_identity(original[expected_name]).get('id'):
            yield {'kind': 'strict_original_paper_object', 'role': role, 'shape_id': key, **loc}
        if re.search(r'\bdoi\b|\b10\.\d{4,9}/', object_text(nodes[key]), re.I):
            yield {'kind': 'strict_paper_opening_doi', 'role': role, 'shape_id': key, **loc}
    header = nodes[ids["header"]]
    if object_text(header) != opening["header"]["text"]:
        yield {"kind": "strict_paper_opening_header", "shape_id": ids["header"], **loc}
    key = ids["paper_cover"]
    cover = nodes[key]
    picture = paper_image(package, part, cover)
    if placeholder is None or picture is None or picture == placeholder:
        yield {'kind': 'strict_paper_opening_missing_source_image', 'shape_id': key, **loc}
    box = box_pt(cover)
    slot = opening["issue_cover"]["box_pt"]
    if box is None or (
        any(box[i + 2] <= 0 or box[i + 2] > slot[i + 2] + 0.25
            or abs(box[i] + box[i + 2] / 2 - slot[i] - slot[i + 2] / 2) > 0.25 for i in (0, 1))
        or all(abs(box[i] - slot[i]) > 0.25 for i in (2, 3))
    ):
        yield {"kind": "strict_paper_cover_geometry", "shape_id": key, "expected_slot_pt": slot, "actual_pt": box, **loc}

    styles = {"paper_summary": (opening["summary"], opening["summary"]["box_pt"], True)}
    field_names = {}
    bullet_fields = {}
    label_style = opening["label"]
    label_height = profile["blue_body"]["single_line_group_header_pt"]
    next_y = opening["fields"][0]["label_box_pt"][1]
    for name, field in zip(PAPER_FIELDS, opening["fields"]):
        label = f"paper_{name}_label"
        label_x, _, label_width, _ = field["label_box_pt"]
        styles[label] = (label_style, (label_x, next_y, label_width, label_height), True)
        caption = field["label"]
        if name == "journal":
            caption = source_label(object_text(nodes[ids["paper_journal"]]), caption)
        field_names[label] = label_style["prefix"] + caption
        bullet_fields[f"paper_{name}"] = field
        value_style = {**opening["value"], **{k: field[k] for k in ("bold", "line_spacing")}, "pt": field["value_pt"]}
        role = f"paper_{name}"
        value_x, _, value_width, _ = field["value_box_pt"]
        value_y = next_y + label_height + field["label_to_value_gap_pt"]
        styles[role] = (value_style, (value_x, value_y, value_width), False)
        value_box = box_pt(nodes[ids[role]])
        if value_box is not None:
            end_y = value_y + value_box[3]
            if "gap_after_value_pt" in field:
                next_y = end_y + field["gap_after_value_pt"]
            elif end_y > opening["summary"]["box_pt"][1] + 0.25:
                yield {"kind": "strict_paper_opening_text_overlaps_summary", "shape_id": ids[role], **loc}
    for role, (style, slot, fixed) in styles.items():
        key = ids[role]
        node = nodes[key]
        where = {"shape_id": key, "role": role, **loc}
        if role in field_names and object_text(node) != field_names[role]:
            yield {"kind": "strict_paper_opening_label", "expected": field_names[role], **where}
        actual = box_pt(node)
        if actual is None or any(abs(a - e) > 0.25 for a, e in zip(actual[:3], slot[:3])) or (
            abs(actual[3] - slot[3]) > 0.25 if fixed else actual[3] <= 0
        ):
            yield {"kind": "strict_paper_opening_geometry", "expected_slot_pt": slot, "actual_pt": actual, **where}
        expected = {"font": opening["font"], "font_pt": style["pt"], "line_spacing": style["line_spacing"],
                    "text_rgb": style["color"]}
        yield from inspect_object(expected, node, None, where)
        if {weight for _, _, weight in run_styles(node)} != {style["bold"]}:
            yield {"kind": "strict_text_bold", "expected": style["bold"], **where}
        body = node.find("p:txBody/a:bodyPr", NS)
        paragraphs = text_paragraphs(node)
        if role in bullet_fields and (len(paragraphs) != 1 or node.find('p:txBody/a:p/a:br', NS) is not None
                                      or any('\n' in (t.text or '') or '\r' in (t.text or '')
                                             for t in node.findall('p:txBody/a:p/a:r/a:t', NS))):
            yield {'kind': 'strict_paper_opening_forced_break', **where}
        anchor = {"middle": "ctr", "top": "t"}[style["anchor"]]
        alignment = {"center": "ctr", "left": "l"}[style["align"]]
        if (body is None or body.get("anchor", "t") != anchor or body.get("wrap", "square") != "square"
                or body.find("a:noAutofit" if fixed else "a:spAutoFit", NS) is None or not paragraphs
                or any(p.find("a:pPr", NS) is None or p.find("a:pPr", NS).get("algn", "l") != alignment
                       or not paper_bullet_matches(p, bullet_fields.get(role), opening["value"])
                       or p.find("a:pPr/a:buAutoNum", NS) is not None
                       for p in paragraphs)):
            yield {"kind": "strict_paper_opening_text_layout", **where}
        if role in field_names and not horizontal_gradient(node, style["gradient"]["color"]):
            yield {"kind": "strict_gradient_fill", **where}
        if role == "paper_summary":
            if re.match(r'^\s*(?:本文|论文)?作者\s*(?:用|通过|采用|使用)', object_text(node)):
                yield {'kind': 'strict_paper_opening_summary_lead', **where}
            fill = node.find("p:spPr/a:solidFill/a:srgbClr", NS)
            if fill is None or fill.get("val", "").upper() != style["fill"] or len(fill):
                yield {"kind": "label_fill_unverified_or_wrong", "expected": style["fill"], **where}
            yield from check_summary_height(node, {}, profile, where)
            if len(paragraphs) != 1 or node.find("p:txBody/a:p/a:br", NS) is not None:
                yield {"kind": "strict_paper_opening_single_line_summary", **where}


def check_gradient_location(key, nodes, direct_ids, layout, loc):
    from template_guard import interval
    node = nodes[key]
    bounds = (interval(node, "x"), interval(node)) if key in direct_ids else (None, None)
    if any(edge is None for edge in bounds):
        yield {"kind": "strict_gradient_location_unverified", "shape_id": key, **loc}
        return
    for frame_id, frame in nodes.items():
        if node_kind(frame, layout) != "outline" or hidden_stroke(frame):
            continue
        edges = (interval(frame, "x"), interval(frame)) if frame_id in direct_ids else (None, None)
        if any(edge is None for edge in edges):
            yield {"kind": "strict_gradient_location_unverified", "shape_id": key, "frame_id": frame_id, **loc}
            continue
        # The shared edge counts as a title attached to the frame. Merely adjacent columns do not.
        x, y = [min(a[1], b[1]) - max(a[0], b[0]) for a, b in zip(bounds, edges)]
        if x >= 0 and y >= 0 and (x > 0 or y > 0):
            yield {"kind": "strict_gradient_in_evidence_frame", "shape_id": key, "frame_id": frame_id, **loc}


def revision_projection(node, changes):
    """Compare all encoded object properties outside the declared edit categories."""
    from template_guard import signature

    node = deepcopy(node)
    for parent in list(node.iter()):
        if "relationships" in changes:
            for key in tuple(parent.attrib):
                if key.startswith("{" + NS["r"] + "}"):
                    parent.attrib.pop(key)
        for child in list(parent):
            name = child.tag.rsplit("}", 1)[-1]
            if "text" in changes and child.tag == "{" + NS["a"] + "}t":
                child.text = "*"
            elif "geometry" in changes and name == "xfrm" and "height" not in changes:
                extent = child.find("a:ext", NS)
                height = extent.get("cy") if extent is not None else None
                if height is None:
                    parent.remove(child)
                else:
                    child.clear()
                    ET.SubElement(child, "{" + NS["a"] + "}ext", {"cy": height})
            elif ("geometry" in changes and name in {"xfrm", "prstGeom", "custGeom", "srcRect"}
                  or "fill_stroke" in changes and parent.tag in {"{" + NS["p"] + "}spPr", "{" + NS["p"] + "}style"}
                  and name in {"noFill", "solidFill", "gradFill", "pattFill", "blipFill", "grpFill", "ln", "lnRef", "fillRef"}
                  or "text_style" in changes and name in {"rPr", "pPr", "bodyPr", "lstStyle", "endParaRPr"}):
                parent.remove(child)
    if "height" in changes:
        for path in ("p:spPr/a:xfrm/a:ext", "p:grpSpPr/a:xfrm/a:ext", "p:xfrm/a:ext"):
            extent = node.find(path, NS)
            if extent is not None:
                extent.attrib.pop("cy", None)
    return signature(node)


def check_peer_markers(groups, loc):
    for group, entries in groups.items():
        signatures = set()
        for _, node in entries:
            for paragraph in text_paragraphs(node):
                props = paragraph.find("a:pPr", NS)
                char = props.find("a:buChar", NS) if props is not None else None
                font = props.find("a:buFont", NS) if props is not None else None
                auto = props.find("a:buAutoNum", NS) if props is not None else None
                signatures.add((char.get("char") if char is not None else None,
                                family_name(font.get("typeface")) if font is not None else None,
                                auto.get("type") if auto is not None else None))
        if len(signatures) > 1:
            yield {"kind": "strict_peer_bullet_mismatch", "peer_group": group,
                   "shape_ids": [i for i, _ in entries], **loc}


def check_stage_axis(key,ids,nodes,matched,loc):
    issue=dict(loc,kind="strict_stage_arrow_axis",shape_id=key,labels=ids)
    if any(matched.get(i)!="pale_label" for i in ids):
        yield issue
        return
    boxes=[box_pt(nodes[i]) for i in (ids[0],key,ids[1])]
    if None in boxes:
        yield issue
        return
    axes=[y+h/2 for x,y,w,h in boxes]
    left,arrow,right=boxes
    if max(axes)-min(axes)>0.01 or left[0]+left[2]>arrow[0] or arrow[0]+arrow[2]>right[0]:
        yield dict(issue,centers_pt=axes)


def check_peer_pale_heights(groups, loc):
    for group, entries in groups.items():
        heights = {key: box[3] if (box := box_pt(node)) else None for key, node in entries}
        measured = [height for height in heights.values() if height is not None]
        if len(measured) < len(heights) or max(measured) - min(measured) > .25:
            yield {"kind": "strict_peer_pale_height", "peer_group": group, "heights_pt": heights, **loc}


def pale_geometry(node):
    geometry = node.find("p:spPr/a:prstGeom", NS)
    if geometry is None:
        return None
    adjustment = geometry.find("a:avLst/a:gd[@name='adj']", NS)
    value = " ".join(adjustment.get("fmla", "").split()) if adjustment is not None else None
    return geometry.get("prst"), value


def check_pale_revision_height(node, old, declaration, profile, loc):
    if old is None or "height" in declaration.get("allowed_changes", []):
        return
    color = old.find("p:spPr/a:solidFill/a:srgbClr", NS)
    before = pale_geometry(old)
    if (color is None or len(color) or color.get("val", "").upper() != profile["colors"]["pale_blue"]
            or not before or before[0] not in {"rect", "roundRect"} or not text_paragraphs(old)):
        return
    after = pale_geometry(node)
    original, updated = box_pt(old), box_pt(node)
    if not original or not updated or abs(original[3] - updated[3]) > .25:
        round_ends = {("rect", None), ("roundRect", "val 50000")}
        conversion = before != after and before in round_ends and after in round_ends
        yield {"kind": "strict_pale_conversion_height" if conversion else "strict_pale_revision_height",
               "expected_pt": original[3] if original else None,
               "actual_pt": updated[3] if updated else None, **loc}

def frame_members(node,key,nodes,matched,direct_ids):
    """Compute the last body object in every frame column from current geometry."""
    body_roles={"body","left_single","left_multiline"}
    bounds = box_pt(node)
    if bounds:
        x, y, w, h = bounds
        columns = []
        for member in sorted(direct_ids - {key}):
            child = box_pt(nodes[member])
            if matched.get(member) in body_roles and child:
                a, b, c, d = child
                # The text can still belong to the frame when it spills below it.
                if x <= a and a + c <= x + w and y <= b < y + h:
                    overlap = [col for col in columns if min(a+c, col[1]) > max(a, col[0])]
                    end = (b + d, member)
                    for col in overlap:
                        columns.remove(col)
                    columns.append((min([a] + [col[0] for col in overlap]),
                                    max([a+c] + [col[1] for col in overlap]),
                                    max([end] + [col[2] for col in overlap])))
        for _, _, (_, text_id) in columns:
            yield text_id


def check_frame_bottom(frame, textbox, layout, loc):
    frame_box, text_box = map(box_pt, (frame, textbox))
    line = frame.find("p:spPr/a:ln", NS)
    if (frame_box is None or text_box is None or node_kind(frame, layout) != "outline"
            or node_kind(textbox, layout) != "textbox" or line is None or line.get("w") is None):
        yield {"kind": "strict_frame_bottom_unmeasurable", **loc}
        return
    x, y, width, height = frame_box
    tx, ty, tw, th = text_box
    if tx < x or tx + tw > x + width or ty < y:
        yield {"kind": "strict_frame_bottom_membership", **loc}
        return
    gap = y + height - (ty + th) - int(line.get("w")) / (2 * EMU_PER_PT)
    if gap <= 0:
        yield {"kind": "strict_frame_bottom_clearance", "actual_pt": gap, **loc}


def check_body_marker(body, title, title_role, profile, loc):
    blue = profile["blue_body"]
    arrow = blue["heading_bullet"]
    font = blue["heading_bullet_font"]
    title_mark = title.find("p:txBody/a:p/a:pPr/a:buChar", NS)
    if title_role in BODY_FILLED_TITLES:
        expected = arrow
    elif title_mark is not None and title_mark.get("char") == arrow:
        expected = "n"
    else:
        return
    for index, paragraph in enumerate(text_paragraphs(body), 1):
        marker = paragraph.find("a:pPr/a:buChar", NS)
        face = paragraph.find("a:pPr/a:buFont", NS)
        if (marker is None or marker.get("char") != expected or face is None
                or family_name(face.get("typeface")) != family_name(font)
                or paragraph.find("a:pPr/a:buAutoNum", NS) is not None
                or paragraph.find("a:pPr/a:buNone", NS) is not None):
            yield {"kind": "strict_body_marker_hierarchy", "paragraph": index, "expected": expected, **loc}


def frame_label_geometry(node):
    preset = node.find("p:spPr/a:prstGeom", NS)
    return preset if preset is not None else node.find("p:spPr/a:custGeom", NS)


def inverted_trapezoid(node, geometry):
    transform = prop_of(node)
    return (geometry is not None and geometry.get("prst") == "trapezoid" and transform is not None
            and (transform.get("flipV") in {"1", "true"} or transform.get("rot") == "10800000"))


def frame_label_box(node, geometry):
    if not inverted_trapezoid(node, geometry):
        return box_pt(node)
    clone = deepcopy(node)
    for key in ("rot", "flipH", "flipV"):
        prop_of(clone).attrib.pop(key, None)
    return box_pt(clone)


def former_frame_label_size(node):
    geometry = frame_label_geometry(node)
    bounds = frame_label_box(node, geometry)
    if bounds is None or geometry is None:
        return None
    if inverted_trapezoid(node, geometry):
        return bounds[2:]
    paths = geometry.findall("a:pathLst/a:path", NS)
    if len(paths) != 1:
        return None
    path = paths[0]
    outline = ["{" + NS["a"] + "}" + tag for tag in ("moveTo", "lnTo", "lnTo", "lnTo", "close")]
    if [command.tag for command in path] != outline:
        return None
    try:
        w, h = int(path.get("w", "0")), int(path.get("h", "0"))
        points = [(int(pt.get("x")), int(pt.get("y"))) for pt in path.findall("*/a:pt", NS)]
    except (TypeError, ValueError):
        return None
    if w <= 0 or h <= 0 or len(points) != 4:
        return None
    horizontal = [abs(b[0] - a[0]) for a, b in zip(points, points[1:] + points[:1]) if a[1] == b[1]]
    if len(horizontal) != 2 or not min(horizontal):
        return None
    ys = [y for _, y in points]
    return max(horizontal) / w * bounds[2], (max(ys) - min(ys)) / h * bounds[3]


def check_frame_label(label, frame, layout, loc, sizing=None, *,
                      required_geometry=None, original=None, documented_size=None):
    geometry = frame_label_geometry(label)
    preset = geometry.get("prst") if geometry is not None else None
    title_box = frame_label_box(label, geometry)
    frame_box = box_pt(frame)
    if required_geometry and preset != required_geometry:
        yield {"kind": "strict_frame_label_geometry", "expected": required_geometry, **loc}
    elif not required_geometry and not (preset == "rect" or inverted_trapezoid(label, geometry)
                                       or label.find("p:spPr/a:custGeom", NS) is not None):
        yield {"kind": "strict_frame_label_geometry", **loc}
    if not title_box or not frame_box or node_kind(frame, layout) != "outline":
        yield {"kind": "strict_frame_label_reference", **loc}
    elif (abs(title_box[0] + title_box[2] / 2 - frame_box[0] - frame_box[2] / 2) > .25
          or abs(title_box[1] + title_box[3] / 2 - frame_box[1]) > .25):
        yield {"kind": "strict_frame_label_alignment", **loc}
    else:
        if title_box[2] >= frame_box[2]:
            yield {"kind": "strict_frame_label_no_side_clearance", **loc}
        if original is not None and preset == required_geometry:
            expected = former_frame_label_size(original) or documented_size
            if expected is None:
                yield {"kind": "strict_frame_label_baseline_size_unverified", **loc}
            elif any(abs(a - b) > .25 for a, b in zip(title_box[2:], expected)):
                yield {"kind": "strict_frame_label_replacement_size", "expected_pt": expected,
                       "actual_pt": title_box[2:], **loc}
        title = object_text(label).strip()
        if sizing:
            height = sizing["short_title_height_pt"]
            if abs(title_box[3] - height) > .25:
                yield {"kind": "strict_frame_label_height", "expected_pt": height, "actual_pt": title_box[3], **loc}
            if re.fullmatch(r"[\u3400-\u9fff]{4,6}", title):
                minimum = sizing["minimum_reference_pt"]
                if len(title) == 6:
                    minimum *= sizing["six_han_characters_width_factor"]
                if title_box[2] + .25 < minimum:
                    yield {"kind": "strict_frame_label_width", "minimum_pt": minimum,
                           "actual_pt": title_box[2], **loc}


def nearby_dividers(key, nodes, direct_ids, color):
    """Return nearby candidate dividers. The contract supplies actual group membership."""
    from template_guard import interval

    target = nodes.get(key)
    if target is None:
        return set()
    bounds = {axis: interval(target, axis) for axis in ("x", "y")}
    closest = {}
    for other in direct_ids - {key}:
        line = nodes.get(other)
        if line is None or not straight_divider(line) or hidden_stroke(line):
            continue
        paint = line.find("p:spPr/a:ln/a:solidFill/a:srgbClr", NS)
        xf = prop_of(line)
        ext = xf.find("a:ext", NS) if xf is not None else None
        if paint is None or paint.get("val") != color or ext is None or int(xf.get("rot", "0")) % 21600000:
            continue
        for axis, across in (("x", "y"), ("y", "x")):
            if int(ext.get("c" + axis)) > 1 or int(ext.get("c" + across)) <= 1:
                continue
            edge, axis_span = bounds[axis], interval(line, axis)
            projection, line_projection = bounds[across], interval(line, across)
            if not edge or not axis_span or not projection or not line_projection:
                continue
            if min(projection[1], line_projection[1]) <= max(projection[0], line_projection[0]):
                continue
            side = (axis, sum(axis_span) >= sum(edge))
            distance = max(0, edge[0] - axis_span[1], axis_span[0] - edge[1])
            if side not in closest or (distance, other) < closest[side]:
                closest[side] = (distance, other)
    return {other for _, other in closest.values()}


def check_footer_relationships(package, nodes, old_nodes, direct_ids, matched, profile, loc):
    size = ET.fromstring(package.read("ppt/presentation.xml")).find("p:sldSz", NS)
    if size is None:
        return
    width, height = (int(size.get(axis)) / EMU_PER_PT for axis in ("cx", "cy"))
    boxes = {key: box_pt(nodes[key]) for key in direct_ids}
    changed = {key for key, box in boxes.items() if key not in old_nodes or box != box_pt(old_nodes[key])}
    summaries = {key for key in direct_ids if matched.get(key) == "summary_label"}
    sources = {key for key in direct_ids if matched.get(key) == "source"}
    for key, box in boxes.items():
        if key in matched or box is None:
            continue
        node = nodes[key]
        if not text_paragraphs(node):
            continue
        # Recognize an unchanged nearby footer even when the edit contract lists only one side.
        if box[2] >= width / 2 and box[1] >= height * .75:
            fill = node.find("p:spPr/a:solidFill/a:srgbClr", NS)
            if fill is not None and fill.get("val") == profile["colors"]["pale_gray"]:
                summaries.add(key)
        if node_kind(node, None) == "textbox" and abs(box[1] + box[3] - height) <= .25:
            sources.add(key)
    for key in sorted(summaries):
        if not (summary := boxes[key]):
            continue
        for sid in sorted(sources - {key}):
            source = boxes[sid]
            if not source or not {key, sid} & changed or not {key, sid} & matched.keys():
                continue
            if (min(summary[0] + summary[2], source[0] + source[2]) > max(summary[0], source[0])
                    and min(summary[1] + summary[3], source[1] + source[3]) - max(summary[1], source[1]) > .25):
                yield {"kind": "strict_summary_source_overlap", "shape_id": key, "source_id": sid, **loc}


COVER_PLACEHOLDER = re.compile(
    r"^(?:汇报人|演讲者|主讲人|单位或学号|单位|日期|汇报题目|报告题目|学术汇报题目|页面标题|"
    r"示例汇报人|示例单位|示例日期|presenter|speaker|affiliation|date|cover title|report title|title|tbd|todo|tbc|xxx+|[-—_？?·]+)$", re.I
)
PLACEHOLDER_FRAGMENT = re.compile(r"待填|待补|待定|未填写|请输入|占位符|\[\s*(?:name|date|title|company)\s*\]", re.I)


def is_placeholder(text):
    compact = re.sub(r"\s+", "", text).strip("：:")
    return (not compact or bool(COVER_PLACEHOLDER.fullmatch(compact) or
                                COVER_PLACEHOLDER.fullmatch(text.strip(" ：:")) or
                                PLACEHOLDER_FRAGMENT.search(text)))


def check_figure_title(node, declaration, nodes, matched, direct_ids, loc):
    from template_guard import interval

    references = declaration.get("figure_ids", [])
    if not references or any(key not in direct_ids or matched.get(key) not in {"picture", "chart"}
                             for key in references):
        yield {"kind": "strict_figure_title_reference", "figure_ids": references, **loc}
        return
    paragraphs = text_paragraphs(node)
    if not paragraphs or any(p.find("a:pPr[@algn='ctr']", NS) is None for p in paragraphs):
        yield {"kind": "strict_figure_title_alignment", **loc}
    title_span = interval(node, "x")
    spans = [interval(nodes[key], "x") for key in references]
    if title_span is None or any(span is None for span in spans):
        yield {"kind": "strict_figure_title_geometry_unverified", **loc}
        return
    center = (min(span[0] for span in spans) + max(span[1] for span in spans)) / 2
    if abs(sum(title_span) / 2 - center) > .25 * EMU_PER_PT:
        yield {"kind": "strict_figure_title_not_centered_over_figure", **loc}
    title_y = interval(node, "y")
    for key, span in zip(references, spans):
        figure_y = interval(nodes[key], "y")
        if title_y is None or figure_y is None:
            yield {"kind": "strict_figure_title_geometry_unverified", "figure_id": key, **loc}
        elif (min(title_span[1], span[1]) > max(title_span[0], span[0])
              and min(title_y[1], figure_y[1]) - max(title_y[0], figure_y[0]) > 1):
            yield {"kind": "strict_figure_title_overlaps_figure", "figure_id": key, **loc}


def review_claims(spec, nodes, matched, number, report):
    """Expose actual text for human review. Object links cannot verify a scientific inference."""
    purpose = spec.get("page_purpose")
    notes = []
    if purpose == "finding" and not spec.get("claims"):
        yield {"kind": "strict_finding_without_claim", "slide": number}
    if not purpose and not spec.get("claims"):
        notes.append("check_empty_claims_without_page_purpose")

    def text(key):
        return object_text(nodes[key]).strip() if key in nodes else ""

    def role_text(*roles):
        return [text(k) for k, role in matched.items() if role in roles and text(k)]

    headings = role_text("heading")
    summaries = role_text("summary", "summary_label")
    if set(headings) & set(summaries):
        notes.append("identical_heading_and_summary")
    links = []
    navigation = {"figure_title", "leader", "connector", "flow_arrow", "group",
                  "main_column_heading", "dark_label", "gradient_label"}
    for claim in spec.get("claims", []):
        cid, ids = claim["claim_id"], claim["evidence_ids"]
        problems = []
        if matched.get(cid) in {"source", "header", "frame", "divider", "leader", "connector", "flow_arrow"}:
            problems.append("invalid_claim_role")
        if len(set(ids)) < len(ids):
            problems.append("duplicate_evidence_id")
        if all(matched.get(i) in navigation for i in ids):
            problems.append("only_titles_or_connectors_as_evidence")
        if problems:
            if purpose:
                yield {"kind": "strict_invalid_claim_link", "slide": number, "claim_id": cid,
                       "evidence_ids": ids, "reasons": problems}
            else:
                notes.extend(problems)
        links.append({"claim_id": cid, "claim_text": text(cid), "source": claim["source"],
                      "evidence": [{"id": i, "role": matched.get(i), "text": text(i)} for i in ids]})
    if report is not None:
        report.append({"slide": number, "page_purpose": purpose, "heading": headings,
                       "summary": summaries, "claims": links, "review": sorted(set(notes))})


def read_slide(package, part, spec, profile, number, baseline=None, version=1, full=False, evidence_review=None):
    layout, master = native_slide_layout(package, part)
    root = ET.fromstring(package.read(part))
    loc = {"slide": number}
    template = spec.get("template")
    portable = (template or {}).get("family")=="portable"
    if template is not None:
        if root.get("showMasterSp") in ("0", "false"):
            yield {"kind": "strict_hidden_master_graphics", **loc}
        for key, path in (("layouts", layout), ("masters", master)):
            from template_guard import matches_fingerprint
            fingerprints = {item.lower() for item in template[key]}
            if not (path in package.namelist() and sha256(package.read(path)).hexdigest() in fingerprints
                    if portable else matches_fingerprint(package, path, fingerprints)):
                yield {"kind": "strict_template_fingerprint", "part_role": key, **loc}
    layout_xml = ET.fromstring(package.read(layout)) if layout in package.namelist() else None
    nodes = indexed_nodes(root)
    old_root = ET.fromstring(baseline.read(part)) if baseline is not None and part in baseline.namelist() else None
    old_nodes = indexed_nodes(old_root) if old_root is not None else {}
    matched = {}
    definitions = {}
    groups = {}
    pale_groups = {}
    for declaration in spec["objects"]:
        if "shape_id" in declaration:
            ids = [declaration["shape_id"]] if declaration["shape_id"] in nodes else []
        else:
            ids = [key for key, node in nodes.items() if object_identity(node).get("name") == declaration["name"]]
        if len(ids) != 1 or ids[0] in matched:
            yield {"kind": "strict_object_identity", "matches": ids, "declaration": declaration, **loc}
            continue
        key = ids[0]
        matched[key] = declaration["role"]
        definitions[key] = declaration
        node = nodes[key]
        where = {**loc, "shape_id": key, "role": declaration["role"]}
        if object_identity(node).get("hidden") in ("1", "true"):
            yield {"kind": "strict_hidden_role_object", **where}
        yield from extra_checks(package, part, node, layout_xml, declaration, profile, where,
                                baseline is None, version, old_nodes.get(key))
        role = declaration["role"]
        if portable and role in COVER_FIELDS | {"cover_kicker","header_rule","header"}:
            from template_guard import BLANK_TITLE, BLANK_DIVIDER
            expected_name={"header":BLANK_TITLE,"header_rule":BLANK_DIVIDER}.get(role,"portable_"+role)
            if object_identity(node).get("name")!=expected_name:
                yield {"kind":"portable_field_mismatch",**where}
        if group := declaration.get("peer_group"):
            target_groups = pale_groups if role in PALE_LABELS else groups
            target_groups.setdefault(group, []).append((key, node))
        if version == 2:
            yield from check_pale_revision_height(node, old_nodes.get(key), declaration, profile, where)
        if declaration["role"] == "connector":
            missing = {end: target for end, target in declaration["attachments"].items()
                       if target == key or target not in nodes}
            if missing:
                yield {"kind": "strict_connector_missing_node", "invalid_endpoints": missing, **where}
    direct_ids = {int(object_identity(n).get("id")) for n in root.find("p:cSld/p:spTree", NS)
                  if n.tag.rsplit("}", 1)[-1] in SHAPE_TAGS}
    from template_guard import interval, objects, signature
    if version == 2:
        new_sources = sorted(key for key, role in matched.items() if role == "source" and key not in old_nodes)
        if new_sources and sum(role == "source" for role in matched.values()) > 1:
            yield {"kind": "strict_multiple_footnotes", "shape_ids": new_sources, **loc}
        for key, role in matched.items():
            declaration = definitions[key]
            edits = set(declaration.get("allowed_changes", []))
            if key in old_nodes and not edits & {"text", "text_style", "geometry"}:
                continue
            node = nodes[key]
            where = {"shape_id": key, **loc}
            if role == "caption":
                yield {"kind": "strict_small_note_outside_footer", **where}
            if role == "source" and (len(text_paragraphs(node)) != 1
                                      or node.find("p:txBody/a:p/a:br", NS) is not None
                                      or any("\n" in (t.text or "") or "\r" in (t.text or "")
                                             for t in node.findall("p:txBody/a:p/a:r/a:t", NS))):
                yield {"kind": "strict_footer_requires_one_line", **where}
            if role == "figure_title":
                yield from check_figure_title(node, declaration, nodes, matched, direct_ids, where)
    if version==2 and root.get('show') not in ('0','false'):
        from hierarchy import inspect_page,header_error
        if baseline is None and spec.get('page_role')=='body':
            yield from inspect_page(nodes,matched,number,spec.get('structure'),box_pt,spec.get('targets'))
        elif baseline is not None and spec.get('page_role')!='paper_opening' and sum(bool(object_text(v)) for v in old_nodes.values())>1:
            for k,r in matched.items():
                if r=='header' and k in old_nodes and object_text(nodes[k])!=object_text(old_nodes[k]):
                    error=header_error(object_text(nodes[k]))
                    if error:
                        yield dict(kind='strict_academic_header',shape_id=k,fix=error,**loc)
    yield from check_peer_markers(groups, loc)
    for key,decl in definitions.items():
        if "stage_label_ids" in decl:
            yield from check_stage_axis(key,decl["stage_label_ids"],nodes,matched,loc)
    yield from check_peer_pale_heights(pale_groups, loc)
    yield from check_footer_relationships(package, nodes, old_nodes, direct_ids, matched, profile, loc)
    if version == 2 and baseline is not None:
        old_direct_ids = {int(object_identity(n).get("id")) for n in objects(old_root)}
        changing = (set(definitions) | set(spec.get("removed_shape_ids", []))) & (direct_ids | old_direct_ids)
        touched = {}
        for key in changing:
            old, new = old_nodes.get(key), nodes.get(key)
            if old is not None and new is not None and all(interval(old, axis) == interval(new, axis) for axis in ("x", "y")):
                continue
            color = profile["colors"]["divider"]
            for line in nearby_dividers(key, old_nodes, old_direct_ids, color) | nearby_dividers(key, nodes, direct_ids, color):
                if line in direct_ids and not definitions.get(line, {}).get("group_spacing"):
                    touched.setdefault(line, []).append(key)
        for line, members in sorted(touched.items()):
            yield {"kind": "divider_neighbor_review_required", "shape_id": line,
                   "changed_shape_ids": sorted(members), **loc}
    body_roles = {"body", "left_single", "left_multiline"}
    for group, entries in {**groups, **pale_groups}.items():
        if baseline is None and len(entries) < 2:
            yield {"kind": "strict_peer_group_missing_members", "peer_group": group, **loc}
    if version == 2 and baseline is None:
        subordinates = {}
        for key, declaration in definitions.items():
            if declaration["role"] == "body" and "title_id" in declaration and "exception" not in declaration:
                subordinates.setdefault(declaration["title_id"], []).append(key)
        for title_id, members in subordinates.items():
            if len(members) > 1:
                registered = {definitions[key].get("peer_group") for key in members}
                if len(registered) != 1 or None in registered:
                    yield {"kind": "strict_peer_group_unregistered", "title_id": title_id,
                           "shape_ids": members, **loc}
    if version == 2 and spec.get("page_role") == "body" and not spec.get("backup_purpose"):
        yield from review_claims(spec, nodes, matched, number, evidence_review)
    for claim in spec.get("claims", []):
        claim_id = claim["claim_id"]
        evidence = claim["evidence_ids"]
        non_evidence = {"header", "header_rule", "divider", "frame", "group_container", "heading", "source", "subheading"}
        if (claim_id not in matched or not object_text(nodes[claim_id]).strip()
                or any(i not in matched or matched[i] in non_evidence for i in evidence)
                or is_placeholder(claim["source"])):
            yield {"kind": "strict_claim_without_registered_evidence", "claim_id": claim_id, **loc}
    for key,role in matched.items():
        declaration = definitions[key]
        where = {**loc, "shape_id": key}
        node = nodes[key]
        if "frame_id" in declaration:
            fid = declaration["frame_id"]
            if fid not in direct_ids or key not in direct_ids or fid == key:
                yield {"kind": "strict_frame_label_reference", "frame_id": fid, **where}
            else:
                previous = old_nodes.get(key)
                original_form = frame_label_geometry(previous) if previous is not None else None
                form = frame_label_geometry(node)
                changed_form = original_form is not None and signature(form) != signature(original_form)
                enforce_rectangle = version == 2 and (previous is None or changed_form)
                frame_label = profile["blue_body"]["frame_label"]
                sizing = frame_label if version == 2 and previous is None and "exception" not in declaration else None
                documented_size = None
                if "exception" in declaration and {"width_pt", "height_pt"} <= declaration.keys():
                    documented_size = declaration["width_pt"], declaration["height_pt"]
                yield from check_frame_label(
                    node, nodes[fid], layout_xml, {**where, "frame_id": fid}, sizing,
                    required_geometry=frame_label["geometry"] if enforce_rectangle else None,
                    original=previous if enforce_rectangle else None,
                    documented_size=documented_size,
                )
        for member in declaration.get("bottom_text_ids", []):
            if key not in direct_ids or member not in direct_ids or member == key:
                yield {"kind": "strict_frame_bottom_unmeasurable", "text_id": member, **where}
            else:
                yield from check_frame_bottom(node, nodes[member], layout_xml, {**where, "text_id": member})
        if full and role in COVER_FIELDS | {"header", "paper_title", "paper_author", "paper_journal", "paper_summary"}:
            value = object_text(node)
            if is_placeholder(value) and (role != 'affiliation' or value.strip()):
                yield {"kind": "strict_unfilled_required_field", "role": role, **where}
            if not portable and role in COVER_FIELDS and object_identity(node).get('name') != profile['template_protection']['cover']['roles'][role]:
                yield {'kind': 'strict_cover_field_swapped', 'role': role, **where}
        needs_role_registration = version == 2 and (
            baseline is None or bool(set(declaration.get("allowed_changes", [])) & {"add", "text_style", "geometry"}))
        if (needs_role_registration and role == "body"
                and not ({"title_id", "body_usage", "exception"} & declaration.keys())):
            yield {"kind": "strict_body_title_unregistered", **where}
        if needs_role_registration and role == "body" and declaration.get("body_usage") == "independent":
            if any(p.find("a:pPr/a:buChar[@char='n']", NS) is not None or
                   p.find("a:pPr/a:buAutoNum", NS) is not None for p in text_paragraphs(node)):
                yield {"kind": "strict_independent_body_marker", **where}
        if needs_role_registration and role == "frame" and key in direct_ids:
            for text_id in frame_members(node,key,nodes,matched,direct_ids):
                if text_id not in declaration.get("bottom_text_ids", []):
                    yield {"kind": "strict_frame_bottom_unregistered", "text_id": text_id, **where}
        if role == "body" and "title_id" in declaration and "exception" not in declaration:
            title_id = declaration["title_id"]
            if title_id == key or matched.get(title_id) not in BODY_FILLED_TITLES | {
                    "subheading", "group", "main_column_heading"}:
                yield {"kind": "strict_body_title_reference", "title_id": title_id, **where}
            else:
                yield from check_body_marker(node, nodes[title_id], matched[title_id], profile,
                                             {**where, "title_id": title_id})
        if role == "heading" and (baseline is None or "heading_gap_pt" in declaration.get("rule_exceptions", {})):
            box = box_pt(node) if key in direct_ids else None
            from template_guard import BLANK_DIVIDER
            reference = next((n for n in objects(root) if object_identity(n).get("name") == BLANK_DIVIDER), None)
            anchors = [reference] if reference is not None else (objects(layout_xml) if layout_xml is not None else [])
            band = max((b[1] for n in anchors if (b := interval(n)) is not None), default=None)
            gap = box[1] - band / EMU_PER_PT if box and band is not None else None
            expected = layout_value(declaration, "heading_gap_pt", profile["blue_body"]["heading_gap_pt"])
            if gap is None or abs(gap - expected) > .25:
                yield {"kind": "strict_heading_gap", "actual_pt": gap, "expected_pt": expected, **where}
        if role == "summary_label":
            box = box_pt(node) if key in direct_ids else None
            old = old_nodes.get(key)
            paint = old.find("p:spPr/a:solidFill/a:srgbClr", NS) if old is not None else None
            old_box = box_pt(old) if paint is not None and paint.get("val") == profile["colors"]["pale_gray"] else None
            blue = profile["blue_body"]
            expected_bottom = blue["single_line_summary_top_pt"] + blue["single_line_summary_label_pt"]
            if old_box is not None:
                expected_bottom = old_box[1] + old_box[3]
            expected_bottom = layout_value(declaration, "summary_bottom_pt", expected_bottom)
            if box is None or abs(box[1] + box[3] - expected_bottom) > .25:
                yield {"kind": "strict_summary_anchor", "expected_bottom_pt": expected_bottom, **where}
        if role == "gradient_label":
            yield from check_gradient_location(key, nodes, direct_ids, layout_xml, loc)
        if role not in ("divider", "left_single", "left_multiline"):
            continue
        if role in ("left_single", "left_multiline"):
            title=declaration["title_id"]
            left=interval(nodes[title],"x") if title in direct_ids else None
            right=interval(nodes[key],"x") if key in direct_ids else None
            tit_y=interval(nodes[title]) if left else None
            box_y=interval(nodes[key]) if right else None
            if (not left or not right or not tit_y or not box_y or left[1]>right[0]
                    or min(tit_y[1],box_y[1])<=max(tit_y[0],box_y[0])
                    or (role == "left_single" and (len(text_paragraphs(nodes[key])) != 1
                                                   or nodes[key].find(".//a:br", NS) is not None))):
                yield {"kind": f"invalid_{role}_pair", "shape_id": key, "title_id": title, **loc}
            continue
        plan=declaration.get("group_spacing")
        if not plan:
            if key not in old_nodes or interval(nodes[key], "x") != interval(old_nodes[key], "x") or (
                    interval(nodes[key], "y") != interval(old_nodes[key], "y")):
                yield {"kind":"divider_needs_geometry_groups","shape_id":key,**loc}
            continue
        if "exemption" in plan:
            continue
        ids=plan["before"]+plan["after"]
        if key in ids or not set([key]+ids)<=direct_ids:
            yield {"kind":"divider_unknown_or_nested_member","shape_id":key,**loc}
            continue
        axis=plan["axis"]
        transform = prop_of(nodes[key])
        length = transform.find("a:ext", NS) if transform is not None else None
        if length is None or int(transform.get("rot", "0")) % 21600000 or int(length.get("c" + axis)) > 1:
            yield {"kind": "strict_divider_axis", "shape_id": key, "axis": axis, **loc}
            continue
        spans={k:interval(nodes[k],axis) for k in [key]+ids}
        if any(value is None for value in spans.values()):
            yield {"kind":"divider_geometry_unverified","shape_id":key,**loc}
            continue
        d1=spans[key][0]-max(spans[k][1] for k in plan["before"])
        d2=min(spans[k][0] for k in plan["after"])-spans[key][1]
        if min(d1,d2)<0 or abs(d1-d2)>1:
            yield {"kind":"divider_unequal_geometry","shape_id":key,"before_pt":d1/EMU_PER_PT,
                   "after_pt":d2/EMU_PER_PT,**loc}
    for gap in spec.get("gaps", []):
        if gap["above"] not in direct_ids or gap["below"] not in direct_ids:
            yield {"kind": "strict_gap_unmeasurable", **loc, **gap}
        elif issue := check_gap(gap, nodes, number):
            yield issue
    if spec.get("page_role") == "paper_opening":
        if baseline is not None:
            for key in nodes.keys() - matched.keys():
                yield {"kind": "strict_paper_opening_extra_object", "shape_id": key, **loc}
        yield from check_paper_opening(package, part, nodes, matched, profile, loc)
    if baseline is None:
        # The pinned donor already verifies every fixed cover object and its order.
        if portable or spec['page_role'] not in {'cover', 'closing'}:
            for key in nodes.keys() - matched.keys():
                ident = object_identity(nodes[key])
                yield {"kind": "strict_undeclared_object", "shape_id": key,
                       "name": ident.get("name"), "text": object_text(nodes[key])[:48], **loc}
        role = spec["page_role"]
        required = {"cover": {"cover_title"} if portable else COVER_FIELDS, "body": {"header", "heading"},
                    "paper_opening": set(), "section": {"header"}, "starter": {"header"}, "closing": set()}[role]
        if role == "body" and spec.get("omit_heading") is True and any(
                v == "header" and object_text(nodes[k]).partition("：")[2].strip() for k,v in matched.items()):
            required = {"header"}
        for missing in required - set(matched.values()):
            yield {"kind": "strict_required_page_role", "role": missing, **loc}
        return
    if strip_shapes(root) != strip_shapes(old_root):
        yield {"kind": "strict_protected_slide_properties", **loc}
    removed = set(spec.get("removed_shape_ids", []))
    if removed - old_nodes.keys() or removed & nodes.keys():
        yield {"kind": "strict_removal_not_matched", "shape_ids": sorted(removed), **loc}
    previous = [key for key in old_nodes if key not in matched and key not in removed]
    current = [key for key in nodes if key not in matched]
    if previous != current:
        yield {"kind": "strict_protected_object_order_or_inventory", **loc}
    for key in set(previous) & set(current):
        if ET.tostring(old_nodes[key]) != ET.tostring(nodes[key]):
            yield {"kind": "strict_unapproved_object_change", "shape_id": key, **loc}
    if version == 2:
        allowed_order = {key for key, definition in definitions.items()
                         if "order" in definition.get("allowed_changes", [])}
        before = [key for key in old_nodes if key in nodes and key not in allowed_order]
        after = [key for key in nodes if key in old_nodes and key not in allowed_order]
        if before != after:
            yield {"kind": "strict_unapproved_object_order", **loc}
        for key, definition in definitions.items():
            changes = set(definition.get("allowed_changes", []))
            if (key not in old_nodes) != ("add" in changes):
                yield {"kind": "strict_object_add_scope", "shape_id": key, **loc}
            elif key in old_nodes and revision_projection(nodes[key], changes) != revision_projection(old_nodes[key], changes):
                yield {"kind": "strict_unapproved_object_properties", "shape_id": key, **loc}


def related_resources(package, slide):
    seen = set()
    pending = [slide]
    while pending:
        part = pending.pop()
        if part in seen:
            continue
        seen.add(part)
        parent, leaf = posixpath.split(part)
        seen.add(posixpath.join(parent, "_rels", leaf + ".rels"))
        pending.extend(path for _, path, external in relationships(package, part).values()
                       if not external and REVISION_RESOURCE.fullmatch(path))
    return seen


def slide_charts(package, slide):
    links = relationships(package, slide)
    root = ET.fromstring(package.read(slide))
    for node in root.iter():
        if node.tag not in {ARTIFACT_NAMESPACE + "chart", f"{{{CHART_EX_NS}}}chart"}:
            continue
        reference = links.get(node.get("{" + NS["r"] + "}id"))
        if reference and not reference[2] and reference[0].lower() in {"chart", "chartex"}:
            yield reference[1], reference[0].lower()


def work_chart_data(package, slides, contract, baseline, issues, review):
    """Check used charts in new work and charts affected by an authorized revision."""
    revision = contract["mode"] == "revision"
    touched_parts = contract.get("related_parts", {})
    old_paths = set(baseline.namelist()) if revision else set()
    targets = {}
    for number, slide in enumerate(slides, 1):
        old_refs = set(slide_charts(baseline, slide)) if slide in old_paths else set()
        spec = contract["slides"].get(str(number), {})
        added_chart = any(item["role"] == "chart" and item.get("allowed_changes") == ["add"]
                          for item in spec.get("objects", ()))
        for part, kind in slide_charts(package, slide):
            if not revision or (part, kind) not in old_refs or added_chart or (
                    touched_parts and related_resources(package, part) & touched_parts.keys()):
                targets.setdefault((part, kind), []).append(number)
    if not targets:
        return None
    try:
        from lxml.etree import XMLSyntaxError
        from recipient_delivery import CHART_WORKBOOK_FAILURES, chart_workbook_findings, is_xlsx, xml
    except ImportError as exc:
        for (part, _), pages in targets.items():
            review.append({"kind": "chart_workbook_pending", "part": part, "slides": pages,
                           "reason": "missing_dependency", "dependency": exc.name})
        return {"status": "NOT_VERIFIED", "parts": len(targets)}
    from template_guard import content_type_map
    types = content_type_map(package)
    paths = set(package.namelist())
    status = "PASS"
    for (part, kind), pages in targets.items():
        location = {"part": part, "slides": pages}
        if part not in paths:
            issues.append({"kind": "chart_part_missing", **location})
            status = "FAIL"
            continue
        if kind == "chartex":
            review.append({"kind": "chart_workbook_pending", "reason": "ChartEx", **location})
            if status != "FAIL":
                status = "NOT_VERIFIED"
            continue

        links = relationships(package, part)

        def resolve_workbook(rid):
            relation = links.get(rid)
            if not relation or relation[0] != "package" or relation[2]:
                return None, None
            target = relation[1]
            content_type = types.get("/" + target, types.get(posixpath.splitext(target)[1][1:], ""))
            if target not in paths or not is_xlsx(target, content_type):
                return target, None
            return target, package.read(target)

        try:
            root = xml(package.read(part))
        except XMLSyntaxError as exc:
            issues.append({"kind": "chart_xml_invalid", "error": str(exc), **location})
            status = "FAIL"
            continue
        from hierarchy import bad_format
        for fmt in {e.get('formatCode','') for e in root.iter() if isinstance(e.tag,str) and e.tag.endswith('}numFmt')}:
            if bad_format(fmt):
                status='FAIL'
                issues.append(dict(kind='strict_literal_decimal_label',format=fmt,**location))
        for finding, detail in chart_workbook_findings(root, resolve_workbook, require_workbook=True):
            row = {"kind": finding, **location, **detail}
            if finding in CHART_WORKBOOK_FAILURES:
                issues.append(row)
                status = "FAIL"
            else:
                review.append(row)
                if status != "FAIL":
                    status = "NOT_VERIFIED"
    return {"status": status, "parts": len(targets)}


def strict_preflight(package, slide_parts, contract, baseline_path, profile, evidence_review=None):
    validate_schema(contract, len(slide_parts))
    specs = contract["slides"]
    if contract["mode"] == "revision":
        if baseline_path is None:
            raise ValueError("revision requires --baseline to point to the pre-edit source")
        if sha256(Path(baseline_path).read_bytes()).hexdigest() != contract["baseline_sha256"].lower():
            raise ValueError("revision baseline does not match the contract")
        with ZipFile(baseline_path) as baseline:
            from template_guard import protect_revision, same_package_metadata
            yield from protect_revision(baseline, package, slide_parts, specs)
            allowed = {slide_parts[int(n) - 1] for n in specs}
            old = set(baseline.namelist())
            new = set(package.namelist())
            related = contract.get("related_parts", {})
            if related:
                for name, expected in related.items():
                    owners = {slide for slide in slide_parts
                              if name in related_resources(baseline, slide) or name in related_resources(package, slide)}
                    actual = sha256(package.read(name)).hexdigest() if name in new else None
                    if not owners or owners - allowed or actual != (expected.lower() if expected else None):
                        yield {"kind": "strict_related_part_scope_or_digest", "part": name, "owners": sorted(owners)}
                allowed.update(related)
            for path in sorted(old | new):
                if path in allowed:
                    continue
                if path in old and path in new:
                    before, after = baseline.read(path), package.read(path)
                    if before == after or same_package_metadata(path, before, after):
                        continue
                yield {"kind": "strict_protected_part_changed", "part": path}
            for page, spec in specs.items():
                number = int(page)
                part = slide_parts[number - 1]
                yield from read_slide(package, part, spec, profile, number, baseline, contract["schema_version"])
        return
    from template_guard import matches_fingerprint, protect_new
    full = contract["mode"] == "full" and contract["schema_version"] == 2
    if full:
        from recipient_delivery import files, slide_order
        order = slide_order(files(package), slide_parts)
        if order is None:
            yield {"kind": "strict_custom_show_unverified"}
        else:
            for number, part in enumerate(slide_parts, 1):
                page = specs[str(number)]
                hidden = ET.fromstring(package.read(part)).get("show") in {"0", "false"}
                if number not in order and (page["page_role"] in {"cover", "paper_opening", "closing"}
                                            or page.get("claims") or not hidden):
                    yield {"kind": "strict_required_slide_not_shown", "slide": number}
                elif hidden and not page.get("backup_purpose"):
                    yield {"kind": "strict_hidden_backup_unregistered", "slide": number}
                elif not hidden and page.get("backup_purpose"):
                    yield {"kind": "strict_backup_visibility_mismatch", "slide": number}
    yield from protect_new(package,slide_parts,contract)
    for path, fingerprint in contract["template"].get("parts", {}).items():
        if not matches_fingerprint(package,path,{fingerprint.lower()}):
            yield {"kind": "strict_template_part_fingerprint", "part": path}
    for number, part in enumerate(slide_parts, 1):
        yield from read_slide(package, part, {**specs[str(number)], "template": contract["template"]},
                              profile, number, version=contract["schema_version"], full=full,
                              evidence_review=evidence_review)
