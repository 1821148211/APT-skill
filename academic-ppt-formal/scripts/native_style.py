"""Common role definitions, text styles and shape bounds for authoring and readback."""
import re
from delivery_preflight import NS, EMU_PER_PT

TEXT_PROFILES = {
    "main_column_heading": ("main_column_heading", "blue"), "structural_output": ("structural_output", "blue"),
    "left_single": ("left_single", "ink"), "left_multiline": ("body", "ink"),
    "heading": ("heading", "blue"), "group": ("group", "blue"), "subheading": ("group", "blue"),
    "figure_title": ("group", "ink"), "local_result": ("group", "blue"),
    "body": ("body", "ink"), "short_body": ("short_body", "ink"),
    "independent_condition": ("independent_condition", "ink"),
    "caption": ("caption", "ink"), "source": ("source", "ink"),
    "result": ("result", "red"), "dark_label": ("group", "white"), "dark_capsule": ("group", "white"), "pale_label": ("group", "blue"),
    "pale_long_label": ("group", "blue"),
    "summary": ("result", "ink"), "summary_label": ("summary_label", "ink"),
}
FIXED_LABELS = {"dark_capsule", "dark_label", "pale_label", "pale_long_label", "summary_label"}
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
BODY_FILLED_TITLES = (FIXED_LABELS - {"summary_label","pale_label"}) | {"gradient_label"}
NATIVE_KINDS = {
    "header": "native_title", "header_rule": "line", "divider": "line", "frame": "outline", "leader": "line",
    "connector": "line", "flow_arrow": "shape", "chart": "chart", "table": "table",
    "picture": "pic", "group_container": "group", "shape": "shape",
    "cover_title": "cover_field", "presenter": "cover_field",
    "affiliation": "cover_field", "date": "cover_field", "cover_kicker": "cover_field",
    "gradient_label": "shape", "flow_node": "shape", **PAPER_ROLES,
}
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


def prop_of(node):
    return node.find("p:spPr/a:xfrm", NS)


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



def check_stage_title(value,size=20):
    """Short label, excluding an optional ordinal. Semantic purpose stays with author."""
    from evidence_parts import _text_span
    name=re.sub(r"^(?:第?\d{1,2}[.、．]?|[①-⑳])\s*", "", value.strip())
    if not name or re.search(r'[。！？；，,;!?\r\n]',value) or _text_span(name,size,True)>size*6:
        raise ValueError("深色圆端只放短名词或序号加短词，请把说明移到签外")
