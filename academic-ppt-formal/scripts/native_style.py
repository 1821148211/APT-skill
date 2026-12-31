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
def _event_on_first_page(image,abbr,year):
    """Consult only the indexed first page for this opening, never an archive URL or bibliography."""
    from pathlib import Path
    from file_records import digest,load
    if not isinstance(image,(str,Path)) or Path(image).name!='p01.png':return False
    p=Path(image)
    try:
        index=load(p.with_name('evidence.json'))['text_index']
        txt=p.with_suffix('.txt')
        if digest(txt)!=index['pages'][0] or digest(p)!=index['opening']:return False
        front=' '.join(txt.read_text('utf8').split())
    except (OSError,ValueError,IndexError,TypeError,KeyError):return False
    event=r'\b(?:to appear (?:at|in)|presented at|proceedings of|accepted (?:at|for|to)|published (?:at|in))\b'
    return bool(re.search(event+r'[^.;]{0,100}\b(?:conference|symposium|workshop)\b[^.;]{0,130}\('+
                          re.escape(abbr)+r'\)[^.;]{0,100}\b'+year+r'\b',front,re.I))


def source_label(citation, default="期刊", *, image=None):
    """Use the cited edition. Do not reclassify a journal by a trailing archive link."""
    ref = citation.strip()
    if re.match(r'(?i)^(?:预印本|(?:https?://)?(?:www\.)?(?:arxiv|biorxiv|medrxiv|chemrxiv|ssrn)(?=[:：./\s]|$))', ref):
        return "预印本"
    if re.match(r'(?i)^(?:会议论文|会议录|(?:in\s+)?proceedings\s+of\s+[^,;。]*?\b(?:conference|symposium|workshop)\b|(?:CVPR|ICCV|ECCV|ICML|ICLR|NeurIPS|AAAI|ACL)\b)', ref):
        return "会议"
    if re.match(r'^(?:未注明|出处不详)$',ref):return '出处'
    abbr=re.match(r'^([A-Z][A-Za-z0-9-]{1,15})[ ,，]+((?:19|20)\d{2})(?!\d)',ref)
    if abbr:
        if _event_on_first_page(image,*abbr.groups()):return '会议'
        # An acronym with a date and place alone does not establish the publication type.
        if re.fullmatch(r'[,，]\s*[^\d,，:：.]+[,，]\s*[^\d,，:：.]+',ref[abbr.end():]):return '出处'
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
    """The available shape width, not the number of characters, limits a stage label."""
    if not value.strip() or any(c in value for c in '\r\n\v'):
        raise ValueError('阶段短签用单行，解释放在签外')
