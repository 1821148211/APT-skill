"""Measure dark row markers and first-line ink in manually isolated white-background crops."""
import argparse
import json
import math
from hashlib import sha256
from pathlib import Path
from zipfile import BadZipFile
from xml.etree.ElementTree import ParseError

from measure_pdf_edges import deck_extent, edges, pdf_page_ratios


def visible(page, box, ratio, fitz):
    if not all(map(math.isfinite, box)) or box[0] >= box[2] or box[1] >= box[3]:
        raise ValueError("Use finite left, top, right, bottom coordinates in slide pt.")
    scale = 8 / ratio[1]
    if (box[2] - box[0]) * (box[3] - box[1]) * scale**2 * ratio[0] * ratio[1] > 12000000:
        raise ValueError("Use a tighter crop around one marker or first line.")
    top, bottom = edges(page, {"box_pt": box}, "y", scale, ratio, fitz)
    if top <= box[1] + 0.125 or bottom >= box[3] - 0.125:
        raise ValueError("Ink touches crop edge. Include whitespace above and below the object.")
    return {"box_pt": box, "top_pt": top, "bottom_pt": bottom, "center_pt": (top + bottom) / 2}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pptx", type=Path)
    parser.add_argument("pdf", type=Path)
    parser.add_argument("--slide", type=int, required=True, help="Physical slide number, starting at 1")
    parser.add_argument("--pair", action="append", required=True, type=float, nargs=8,
                        help="Marker then first-line crop, each left top right bottom in slide pt")
    args = parser.parse_args()
    try:
        import pymupdf as fitz
        source, export = args.pptx.read_bytes(), args.pdf.read_bytes()
        count, size = deck_extent(source)
        if not 1 <= args.slide <= count:
            raise ValueError("Slide number outside the deck.")
        rows = []
        with fitz.open(stream=export, filetype="pdf") as doc:
            ratio = pdf_page_ratios(doc, count, size)[args.slide - 1]
            page = doc[args.slide - 1]
            for pair in args.pair:
                marker, title = (visible(page, box, ratio, fitz) for box in (pair[:4], pair[4:]))
                rows.append({"marker": marker, "title": title,
                             "move_y_pt": title["center_pt"] - marker["center_pt"]})
        print(json.dumps({"pptx_sha256": sha256(source).hexdigest(), "pdf_sha256": sha256(export).hexdigest(),
                          "slide": args.slide, "step_pt": 0.125, "rows": rows}, indent=2))
    except (ImportError, ValueError, OSError, BadZipFile, KeyError, ParseError, RuntimeError) as error:
        parser.error(str(error))


if __name__ == "__main__":
    main()
