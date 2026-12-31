"""Verify a page mapping and scoped resource changes for a structural revision."""
import argparse
from hashlib import sha256
import json
from pathlib import Path
from zipfile import ZipFile

from delivery_preflight import presentation_slide_parts
from lxml.etree import XMLSyntaxError
from recipient_delivery import files, part_types, P, PRESENTATION, relation_graph, slide_order, target_part, xml
from template_guard import signature

ASPECTS = {"content", "layout", "notes", "relationships", "visibility"}

GLOBAL_ASPECTS = {"slide_size", "default_text_style", "show_settings", "embedded_fonts"}

OFFICE_TYPES = "application/vnd.openxmlformats-officedocument."
RELATIONSHIP_TYPES = {
    name: {f"{OFFICE_TYPES}presentationml.{name}+xml"}
    for name in ("slide", "slideLayout", "slideMaster", "notesSlide", "notesMaster", "presProps")
}
RELATIONSHIP_TYPES.update({
    "officeDocument": {f"{OFFICE_TYPES}presentationml.{kind}.main+xml"
                       for kind in ("presentation", "template", "slideshow")} | {
                           f"application/vnd.ms-powerpoint.{kind}.macroEnabled.main+xml"
                           for kind in ("presentation", "template", "slideshow")},
    "chart": {f"{OFFICE_TYPES}drawingml.chart+xml"},
    "chartEx": {"application/vnd.ms-office.chartex+xml"},
    "theme": {f"{OFFICE_TYPES}theme+xml"},
})
def package_issues(parts, pages, graph, types, side):
    if not any(rel.get("Type", "").endswith("/officeDocument") and
               rel.get("TargetMode") != "External" and
               target_part("", rel.get("Target", "")) == PRESENTATION for rel in graph.get("", ("", []))[1]):
        yield {"kind": "invalid_office_document_entry", "file": side}
    for page in pages:
        if types.get(page) not in RELATIONSHIP_TYPES["slide"]:
            yield {"kind": "invalid_slide_content_type", "file": side, "part": page, "actual": types.get(page)}
    visited, pending = set(), [""]
    while pending:
        owner = pending.pop()
        if owner in visited:
            continue
        visited.add(owner)
        for rel in graph.get(owner, ("", []))[1]:
            if rel.get("TargetMode") == "External":
                continue
            raw_target = rel.get("Target")
            target = target_part(owner, raw_target) if raw_target else None
            location = {"file": side, "part": owner, "relationship": rel.get("Id"), "target": target}
            if target not in parts:
                yield {"kind": "missing_relationship_target", **location}
                continue
            kind = rel.get("Type", "").rsplit("/", 1)[-1]
            actual = types.get(target)
            allowed = RELATIONSHIP_TYPES.get(kind)
            if not actual or (allowed is not None and actual not in allowed) or (
                    kind == "image" and not actual.startswith("image/")):
                yield {"kind": "invalid_relationship_content_type", "actual": actual, **location}
            pending.append(target)


def global_snapshot(parts, graph, types):
    presentation = xml(parts[PRESENTATION])
    links = graph.get(PRESENTATION, ("", []))[1]

    def select(tag):
        return signature(presentation.find(P + tag))

    settings = []
    fonts = []
    for rel in links:
        kind = rel.get("Type", "").rsplit("/", 1)[-1]
        if kind not in {"presProps", "font"}:
            continue
        target = rel.get("Target")
        if rel.get("TargetMode") == "External":
            value = ("external", target)
        else:
            name = target_part(PRESENTATION, target)
            data = parts.get(name)
            if data is None:
                raise ValueError(f"Missing presentation-level {kind} resource")
            value = (signature(xml(data).find(P + "showPr")) if kind == "presProps"
                     else (types[name], sha256(data).hexdigest()))
        if kind == "presProps":
            if value is not None:
                settings.append(value)
        else:
            fonts.append((rel.get("Id"), value))
    # Some producers save presProps without the expected presentation relationship.
    if not any(r.get("Type", "").endswith("/presProps") for r in links) and "ppt/presProps.xml" in parts:
        value = signature(xml(parts["ppt/presProps.xml"]).find(P + "showPr"))
        if value is not None:
            settings.append(value)
    return {
        "slide_size": select("sldSz"),
        "default_text_style": select("defaultTextStyle"),
        "show_settings": (select("showPr"), select("custShowLst"), tuple(sorted(settings, key=repr))),
        "embedded_fonts": (select("embeddedFontLst"), tuple(sorted(fonts, key=repr)),
                           presentation.get("embedTrueTypeFonts", "0") in {"1", "true"},
                           presentation.get("saveSubsetFonts", "0") in {"1", "true"}),
    }


def snapshot(parts, pages, graph, types):
    def links(name):
        return sorted(graph.get(name, ("", []))[1], key=lambda rel: rel.get("Id"))

    # Only the part payload is context free. A back-reference depends on the
    # current traversal path, so never cache a fully expanded subtree by name.
    payload = {}

    def resource(name, ancestors):
        if name in ancestors:
            return ("back_reference", ancestors.index(name))
        if name not in payload:
            data = parts[name]
            payload[name] = signature(xml(data)) if name.endswith(".xml") else sha256(data).hexdigest()
        return (types[name], payload[name],
                tuple(describe(name, rel, (*ancestors, name)) for rel in links(name)))

    def describe(owner, rel, stack):
        dest = rel.get("Target")
        body = dest if rel.get("TargetMode") == "External" else resource(target_part(owner, dest), stack)
        return rel.get("Id"), rel.get("Type"), body

    result = []
    for name in pages:
        page = xml(parts[name])
        visible = page.attrib.pop("show", "true") not in {"0", "false"}
        item = {"content": (types[name], signature(page)), "visibility": visible,
                "layout": [], "notes": [], "relationships": []}
        for rel in links(name):
            kind = rel.get("Type", "").rsplit("/", 1)[-1]
            aspect = {"slideLayout": "layout", "notesSlide": "notes"}.get(kind, "relationships")
            item[aspect].append(describe(name, rel, (name,)))
        result.append(item)
    return result


def verify(old_path, new_path, plan):
    old_digest = sha256(old_path.read_bytes()).hexdigest()
    new_digest = sha256(new_path.read_bytes()).hexdigest()
    if plan.get("baseline_sha256") != old_digest or plan.get("revised_sha256") != new_digest:
        raise ValueError("Page mapping must bind both saved PPTX files")
    with ZipFile(old_path) as old, ZipFile(new_path) as new:
        old_pages, new_pages = presentation_slide_parts(old), presentation_slide_parts(new)
        old_parts, new_parts = files(old), files(new)
    old_graph, new_graph = relation_graph(old_parts), relation_graph(new_parts)
    old_types, new_types = part_types(old_parts), part_types(new_parts)
    issues = [
        *package_issues(old_parts, old_pages, old_graph, old_types, "baseline"),
        *package_issues(new_parts, new_pages, new_graph, new_types, "revised"),
    ]
    if issues:
        return dict(status="FAIL", baseline_sha256=old_digest, revised_sha256=new_digest, issues=issues)
    before = snapshot(old_parts, old_pages, old_graph, old_types)
    after = snapshot(new_parts, new_pages, new_graph, new_types)
    remaining_old = set(range(1, len(before) + 1))
    remaining_new = set(range(1, len(after) + 1))
    allow_global = plan.get("allow_global", {})
    if (not isinstance(allow_global, dict) or set(allow_global) - GLOBAL_ASPECTS
            or any(not isinstance(reason, str) or not reason.strip() for reason in allow_global.values())):
        raise ValueError("allow_global must map recognized global aspects to their authorization reason")
    old_global = global_snapshot(old_parts, old_graph, old_types)
    new_global = global_snapshot(new_parts, new_graph, new_types)
    changed_global = sorted(key for key in GLOBAL_ASPECTS if old_global[key] != new_global[key])
    for key in changed_global:
        if key not in allow_global:
            issues.append({"kind": "unapproved_global_change", "aspect": key})
    for item in plan["pages"]:
        if not isinstance(item, dict) or not {"old", "new"} <= item.keys() or item.keys() - {"old", "new", "purpose", "allow"}:
            raise ValueError("Every mapping row needs old and new page numbers or null")
        left, right = item["old"], item["new"]
        changes = item.get("allow", [])
        purpose = item.get("purpose", "")
        if ((left is None and right is None) or not isinstance(changes, list)
                or any(not isinstance(c, str) or c not in ASPECTS for c in changes)
                or not isinstance(purpose, str)):
            raise ValueError("Invalid structural revision row")
        for index, remaining in ((left, remaining_old), (right, remaining_new)):
            if index is None:
                continue
            if type(index) is not int or index not in remaining:
                raise ValueError("Duplicate or unknown page in mapping")
            remaining.remove(index)
        if (None in (left, right) or left != right or changes) and not purpose.strip():
            issues.append({"kind": "structural_change_without_purpose", "old": left, "new": right})
        if None not in (left, right):
            actual = {key for key in ASPECTS if before[left - 1][key] != after[right - 1][key]}
            if missing := actual - set(changes):
                issues.append({"kind": "unapproved_page_change", "old": left, "new": right, "aspects": sorted(missing)})
    if remaining_old or remaining_new:
        issues.append({"kind": "incomplete_mapping", "old": sorted(remaining_old), "new": sorted(remaining_new)})
    old_order = slide_order(old_parts, old_pages)
    new_order = slide_order(new_parts, new_pages)
    if ("baseline_show_order" not in plan or "revised_show_order" not in plan or old_order is None
            or new_order is None or plan["baseline_show_order"] != old_order
            or plan["revised_show_order"] != new_order):
        issues.append({"kind": "slideshow_order_unverified", "before": old_order, "after": new_order})
    return dict(status="FAIL" if issues else "PASS", baseline_sha256=old_digest, revised_sha256=new_digest,
                baseline_show_order=old_order, revised_show_order=new_order, issues=issues,
                global_changes=[dict(aspect=key, authorization=allow_global.get(key)) for key in changed_global])


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("baseline", type=Path)
    parser.add_argument("revised", type=Path)
    parser.add_argument("mapping", type=Path)
    args = parser.parse_args()
    try:
        result = verify(args.baseline, args.revised, json.loads(args.mapping.read_text("utf-8-sig")))
    except (OSError, ValueError, KeyError, TypeError, XMLSyntaxError) as exc:
        parser.error(str(exc))
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return int(result["status"] != "PASS")


if __name__ == "__main__":
    raise SystemExit(main())
