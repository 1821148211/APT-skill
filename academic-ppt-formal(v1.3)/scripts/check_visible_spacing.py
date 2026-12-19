"""Check recorded visible divider measurements against the final PPTX and rendered PDF."""

import argparse
from hashlib import sha256
from io import BytesIO
import json
from pathlib import Path
from tempfile import TemporaryDirectory
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

from check_pptx_style import presentation_slide_parts
from delivery_preflight import EMU_PER_PT, NS, object_identity
from measure_pdf_edges import deck_extent, measure_regions, pdf_page_ratios
from strict_delivery import fields, hidden_stroke, indexed_nodes, nonempty, number, prop_of, straight_divider, validate_schema


def slide_coordinate(node, parents, axis, coordinate):
    """Map one coordinate through nested, unrotated group frames."""
    dimension = "cx" if axis == "x" else "cy"
    flip = "flipH" if axis == "x" else "flipV"
    parent = parents.get(node)
    while parent is not None and parent.tag == f"{{{NS['p']}}}grpSp":
        transform = parent.find("p:grpSpPr/a:xfrm", NS)
        if transform is None or int(transform.get("rot", "0")) % 21600000:
            return None
        offset, extent, content_offset, content_extent = [
            transform.find(f"a:{tag}", NS) for tag in ("off", "ext", "chOff", "chExt")
        ]
        if any(value is None for value in (offset, extent, content_offset, content_extent)):
            return None
        child_length = int(content_extent.get(dimension))
        length = int(extent.get(dimension))
        if child_length <= 0 or length <= 0:
            return None
        within = (coordinate - int(content_offset.get(axis))) * length / child_length
        coordinate = int(offset.get(axis)) + (length - within if transform.get(flip) in ("1", "true") else within)
        parent = parents.get(parent)
    return coordinate / EMU_PER_PT


def declared_dividers(package, parts, contract):
    expected, issues = {}, []
    for page, declared in contract["slides"].items():
        page_number = int(page)
        root = ET.fromstring(package.read(parts[page_number - 1]))
        nodes = indexed_nodes(root)
        parents = {child: parent for parent in root.iter() for child in parent}
        seen = set()
        for spec in declared["objects"]:
            if spec["role"] != "divider" or "visible_spacing" not in spec:
                continue
            if "shape_id" in spec:
                ids = [spec["shape_id"]] if spec["shape_id"] in nodes else []
            else:
                ids = [i for i, node in nodes.items() if spec["name"] == object_identity(node).get("name")]
            if len(ids) != 1 or ids[0] in seen:
                issues.append({"kind": "visible_divider_identity", "slide": page_number, "object": spec})
                continue
            shape_id = ids[0]
            seen.add(shape_id)
            loc = {"slide": page_number, "shape_id": shape_id}
            plan = spec.get("visible_spacing")
            node = nodes[shape_id]
            if not straight_divider(node):
                issues.append({"kind": "visible_divider_not_native_line", **loc})
                continue
            if hidden_stroke(node):
                issues.append({"kind": "visible_divider_invisible_stroke", **loc})
                continue
            if "exemption" in plan:
                continue
            transform = prop_of(node)
            offset = transform.find("a:off", NS) if transform is not None else None
            extent = transform.find("a:ext", NS) if transform is not None else None
            axis = plan["axis"]
            if offset is None or extent is None or transform.get("rot", "0") != "0":
                issues.append({"kind": "visible_divider_unmeasurable", **loc})
                continue
            along = int(extent.get("cy" if axis == "y" else "cx"))
            across = int(extent.get("cx" if axis == "y" else "cy"))
            if along != 0 or across <= 0:
                issues.append({"kind": "visible_divider_axis", "axis": axis, **loc})
                continue
            center = slide_coordinate(node, parents, axis, int(offset.get(axis)))
            if center is None:
                issues.append({"kind": "visible_divider_unmeasurable_group", **loc})
                continue
            expected[page_number, shape_id] = (plan, center)
    return expected, issues


def evaluate(expected, evidence, dimensions):
    issues, results = [], []
    seen = set()
    for row in evidence:
        required = {"slide", "shape_id", "step_pt", "previous_end_pt", "line_near_pt", "line_far_pt", "next_start_pt"}
        fields(row, required, required, "measurement")
        key = row["slide"], row["shape_id"]
        if any(type(value) is not int or value < 1 for value in key):
            raise ValueError("measurement needs positive slide and shape IDs")
        loc = {"slide": key[0], "shape_id": key[1]}
        if key in seen:
            issues.append({"kind": "duplicate_visible_measurement", **loc})
            continue
        seen.add(key)
        if key not in expected:
            issues.append({"kind": "unexpected_visible_measurement", **loc})
            continue
        plan, center = expected[key]
        step = row["step_pt"]
        edges = [row[k] for k in ("previous_end_pt", "line_near_pt", "line_far_pt", "next_start_pt")]
        if not number(step) or not 0 < step <= .5 or any(not number(value) for value in edges):
            raise ValueError("measurements need numeric slide points and a positive reading step up to 0.5 pt")
        previous, near, far, following = edges
        first_gap = near - previous
        second_gap = following - far
        results.append({**loc, "axis": plan["axis"], "before": plan["before"], "after": plan["after"],
                        "gaps_pt": [round(first_gap, 4), round(second_gap, 4)]})
        if min(edges) < 0 or max(edges) > dimensions[plan["axis"]] or near >= far:
            issues.append({"kind": "invalid_visible_edges", **loc})
        elif abs((near + far) / 2 - center) > step + 1e-8:
            issues.append({"kind": "measured_edge_not_at_declared_line", "pptx_center_pt": center, **loc})
        elif first_gap <= 0 or second_gap <= 0:
            issues.append({"kind": "visible_divider_touches_content", **loc})
        elif abs(first_gap - second_gap) > 2 * step + 1e-8:
            issues.append({"kind": "unequal_visible_spacing", "gaps_pt": [first_gap, second_gap], **loc})
    for slide, shape_id in sorted(expected.keys() - seen):
        issues.append({"kind": "missing_visible_measurement", "slide": slide, "shape_id": shape_id})
    return results, issues


def fresh_wps_pdf(pptx, destination, hidden_pages):
    from pywintypes import com_error
    from textbox_geometry import open_wps

    try:
        with open_wps(pptx) as (app, deck):
            renderer = f"WPS {app.Version}"
            for index in hidden_pages:
                # Export all physical pages. Only this read-only application session is changed.
                deck.Slides(index).SlideShowTransition.Hidden = 0
            deck.SaveAs(str(destination), 32)
    except com_error as exc:
        raise ValueError(f"WPS could not export the physical pages: {exc}") from exc
    return renderer


def compare_wps_pages(pptx, pptx_hash, doc, slide_count, slide, hidden_pages, fitz):
    with TemporaryDirectory(prefix="academic-ppt-pdf-") as directory:
        reference = Path(directory) / "physical-pages.pdf"
        renderer = fresh_wps_pdf(pptx, reference, hidden_pages)
        if sha256(pptx.read_bytes()).hexdigest() != pptx_hash:
            raise ValueError("The PPTX changed while exporting the comparison PDF.")
        with fitz.open(reference) as fresh:
            pdf_page_ratios(fresh, slide_count, slide)
            different = []
            for index, (supplied_page, fresh_page) in enumerate(zip(doc, fresh), 1):
                supplied = supplied_page.get_pixmap(dpi=144)
                rendered = fresh_page.get_pixmap(dpi=144)
                if ((supplied.width, supplied.height) != (rendered.width, rendered.height)
                        or supplied.digest != rendered.digest):
                    different.append(index)
    return renderer, different


def check(pptx, pdf, contract_path, evidence_path, *, regions=None, wps=False):
    contract = json.loads(contract_path.read_text(encoding="utf-8-sig"))
    evidence = json.loads(evidence_path.read_text(encoding="utf-8-sig"))
    keys = {"pptx_sha256", "pdf_sha256", "renderer", "export_operation", "measurements"}
    fields(evidence, keys, keys, "rendered evidence")
    if (not nonempty(evidence["renderer"]) or not nonempty(evidence["export_operation"])
            or not isinstance(evidence["measurements"], list)):
        raise ValueError("rendered evidence needs the application, export operation and measurements")
    pptx_bytes, pdf_bytes = pptx.read_bytes(), pdf.read_bytes()
    if not pdf_bytes.startswith(b"%PDF-"):
        raise ValueError("the render evidence must be a PDF")
    hashes = {"pptx_sha256": sha256(pptx_bytes).hexdigest(), "pdf_sha256": sha256(pdf_bytes).hexdigest()}
    invalid = [key for key in hashes if evidence[key] != hashes[key]]
    if invalid:
        return {"passed": False, "status": "FAIL",
                "issues": [{"kind": "stale_rendered_evidence", "files": invalid}]}
    slide_count, slide = deck_extent(pptx_bytes)
    dimensions = dict(zip(("x", "y"), slide))
    with ZipFile(BytesIO(pptx_bytes)) as pkg:
        parts = presentation_slide_parts(pkg)
        validate_schema(contract, len(parts))
        hidden_pages = [index for index, part in enumerate(parts, 1)
                        if ET.fromstring(pkg.read(part)).get("show") in {"0", "false"}]
        expected, issues = declared_dividers(pkg, parts, contract)
        if not expected and not issues:
            issues.append({"kind": "no_visible_spacing_targets"})
    results, measured_issues = evaluate(expected, evidence["measurements"], dimensions)
    issues.extend(measured_issues)
    report = {"renderer": evidence["renderer"], "export_operation": evidence["export_operation"],
              "plan_count": len(expected), "results": results, "issues": issues, "pending": [],
              "recorded_spacing": "FAIL" if issues else "PASS", "page_alignment": "NOT_VERIFIED",
              "pixel_measurements": "NOT_VERIFIED"}
    pending = report["pending"]
    try:
        import pymupdf as fitz
    except ImportError:
        pending.append({"kind": "pdf_parser_unavailable", "dependency": "PyMuPDF"})
    else:
        with fitz.open(stream=pdf_bytes, filetype="pdf") as doc:
            ratios = pdf_page_ratios(doc, slide_count, slide)
            if regions is not None:
                plan = json.loads(regions.read_text("utf-8-sig"))
                invalid_regions = [{"slide": row["slide"], "shape_id": row["shape_id"], "axis": row["axis"]}
                                   for row in plan["regions"]
                                   if (key := (row["slide"], row["shape_id"])) not in expected
                                   or expected[key][0]["axis"] != row["axis"]]
                if invalid_regions:
                    issues.append({"kind": "pdf_region_does_not_match_divider", "regions": invalid_regions})
                else:
                    measured = measure_regions(doc, ratios, plan, fitz)
                    order = lambda item: (item["slide"], item["shape_id"])
                    if sorted(measured, key=order) != sorted(evidence["measurements"], key=order):
                        issues.append({"kind": "recorded_edges_do_not_match_pdf_regions"})
                    else:
                        report["pixel_measurements"] = "PASS"
                if report["pixel_measurements"] != "PASS":
                    report["pixel_measurements"] = "FAIL"
            else:
                pending.append({"kind": "pdf_regions_not_remeasured"})
            if wps:
                try:
                    renderer, different = compare_wps_pages(
                        pptx, hashes["pptx_sha256"], doc, slide_count, slide, hidden_pages, fitz)
                except (ImportError, OSError, ValueError, RuntimeError) as exc:
                    pending.append({"kind": "fresh_pdf_export_unverified", "error": str(exc)})
                else:
                    report["comparison_renderer"] = renderer
                    if different:
                        report["page_alignment"] = "FAIL"
                        issues.append({"kind": "pdf_page_render_mismatch", "physical_pages": different})
                    else:
                        report["page_alignment"] = "PASS"
            else:
                pending.append({"kind": "pdf_origin_unverified"})
    report["status"] = "FAIL" if issues else "NOT_VERIFIED" if pending else "PASS"
    report["passed"] = report["status"] == "PASS"
    return report


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    for argument in ("pptx", "pdf", "contract", "measurements"):
        parser.add_argument(argument, type=Path)
    parser.add_argument("--regions", type=Path, help="Remeasure the recorded bands from the supplied PDF")
    parser.add_argument("--wps", action="store_true", help="Compare physical pages against a new background WPS export")
    args = parser.parse_args()
    if args.wps and not args.regions:
        parser.error("--wps requires --regions to verify the recorded pixel edges")
    try:
        result = check(args.pptx, args.pdf, args.contract, args.measurements, regions=args.regions, wps=args.wps)
    except (OSError, ValueError, KeyError, TypeError, RuntimeError, BadZipFile, ET.ParseError) as exc:
        result = {"passed": False, "status": "FAIL",
                  "issues": [{"kind": "invalid_visible_spacing_input", "error": str(exc)}]}
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return {"PASS": 0, "FAIL": 1, "NOT_VERIFIED": 2}[result["status"]]


if __name__ == "__main__":
    raise SystemExit(main())
