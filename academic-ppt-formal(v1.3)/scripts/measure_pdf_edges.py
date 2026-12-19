"""Read visible pixels in reviewer-selected bands into the spacing evidence schema."""

import argparse
from hashlib import sha256
from io import BytesIO
import json
import math
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

from check_pptx_style import presentation_slide_parts
from delivery_preflight import EMU_PER_PT, NS


def edges(page, values, axis, scale, slide_pt, fitz):
    rect=fitz.Rect([value*slide_pt[0 if i%2==0 else 1] for i,value in enumerate(values["box_pt"])])
    if rect.is_empty or not page.rect.contains(rect):
        raise ValueError("Measurement band is empty or outside the PDF page.")
    pix=page.get_pixmap(matrix=fitz.Matrix(scale,scale),clip=rect,colorspace=fitz.csRGB,alpha=False)
    samples=memoryview(pix.samples)
    length=pix.height if axis=="y" else pix.width
    cross=pix.width if axis=="y" else pix.height
    selected=[]
    rgb=values.get("rgb")
    for along in range(length):
        count=0
        for across in range(cross):
            x,y=(across,along) if axis=="y" else (along,across)
            start=y*pix.stride+x*3
            pixel=samples[start:start+3]
            matches=(max(abs(a-b) for a,b in zip(pixel,rgb))<=values.get("tolerance",12)
                     if rgb else max(pixel)<values.get("dark_below",175))
            if matches:
                count+=1
        if count>=values.get("min_pixels",3):
            selected.append(along)
    if not selected:
        raise ValueError(f"No painted edge in region {values['box_pt']}")
    origin=pix.y if axis=="y" else pix.x
    divisor=scale*slide_pt[0 if axis=="x" else 1]
    return [(origin+selected[0])/divisor,(origin+selected[-1]+1)/divisor]


def deck_extent(pptx_data):
    with ZipFile(BytesIO(pptx_data)) as package:
        slide_count = len(presentation_slide_parts(package))
        size = ET.fromstring(package.read("ppt/presentation.xml")).find("p:sldSz", NS)
    if size is None or not slide_count:
        raise ValueError("Presentation has no physical pages or declared slide dimensions.")
    slide = [int(size.get(dimension)) / EMU_PER_PT for dimension in ("cx", "cy")]
    if min(slide) <= 0:
        raise ValueError("Presentation slide dimensions must be positive.")
    return slide_count, slide


def pdf_page_ratios(doc, slide_count, slide):
    if not doc.is_pdf or doc.is_repaired or doc.needs_pass:
        raise ValueError("Use a readable, unrepaired, unencrypted PDF.")
    if doc.page_count != slide_count:
        raise ValueError("Use a full export with one PDF page per physical PPTX slide, including hidden slides, in file order.")
    ratios = []
    for index, page in enumerate(doc, 1):
        width, height = page.rect.width, page.rect.height
        if min(width, height) <= 0 or abs(width - height * slide[0] / slide[1]) > 1:
            raise ValueError(f"PDF page {index} does not match the PPTX slide aspect ratio.")
        ratios.append((width / slide[0], height / slide[1]))
    return ratios


def measure_regions(doc, ratios, plan, fitz):
    measurements = []
    for item in plan["regions"]:
        slide_number = item["slide"]
        if type(slide_number) is not int or not 1 <= slide_number <= len(ratios):
            raise ValueError(f"Region slide must be an integer between 1 and {len(ratios)}.")
        ratio = ratios[slide_number - 1]
        scale = item.get("scale", 8)
        if type(scale) not in (int, float) or not math.isfinite(scale) or scale <= 0:
            raise ValueError("Region scale must be a positive finite number.")
        axis = item["axis"]
        if axis not in ("x", "y"):
            raise ValueError("Region axis must be x or y.")
        page = doc[slide_number - 1]
        bands = [edges(page, item[key], axis, scale, ratio, fitz) for key in ("before", "line", "after")]
        measurements.append({"slide": slide_number, "shape_id": item["shape_id"],
                             "step_pt": 1 / (scale * ratio[axis == "y"]),
                             "previous_end_pt": bands[0][1], "line_near_pt": bands[1][0],
                             "line_far_pt": bands[1][1], "next_start_pt": bands[2][0]})
    return measurements


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    for name in ("pptx","pdf","regions"):
        parser.add_argument(name,type=Path)
    parser.add_argument("--output",type=Path,required=True)
    args=parser.parse_args()
    if args.output.resolve() in {p.resolve() for p in (args.pptx,args.pdf,args.regions)}:
        parser.error("Output must not overwrite an input.")
    try:
        import pymupdf as fitz
    except ImportError:
        parser.error("PDF measurement requires PyMuPDF. Use an environment with PyMuPDF or record measurements in WPS.")
    try:
        plan=json.loads(args.regions.read_text("utf-8-sig"))
        pptx_data, pdf_data = args.pptx.read_bytes(), args.pdf.read_bytes()
        slide_count, slide = deck_extent(pptx_data)
        if any(not isinstance(plan.get(field), str) or not plan[field].strip()
               for field in ("renderer", "export_operation")):
            raise ValueError("Record the actual renderer name/version and export_operation")
        with fitz.open(stream=pdf_data, filetype="pdf") as doc:
            ratios = pdf_page_ratios(doc, slide_count, slide)
            measurements = measure_regions(doc, ratios, plan, fitz)
        data={"pptx_sha256":sha256(pptx_data).hexdigest(),"pdf_sha256":sha256(pdf_data).hexdigest(),
              "renderer":plan["renderer"],"export_operation":plan["export_operation"],"measurements":measurements}
        args.output.write_text(json.dumps(data,ensure_ascii=False,indent=2),encoding="utf-8")
    except (OSError, KeyError, ValueError, TypeError, IndexError, RuntimeError, BadZipFile, ET.ParseError) as error:
        parser.error(str(error))


if __name__=="__main__":
    main()
