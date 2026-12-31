"""Place reference and rendered slide pairs side by side at the same width. No scoring."""
from pathlib import Path
from argparse import ArgumentParser
import json
from hashlib import sha256
import io


def read_page(spec, width):
    from PIL import Image, ImageOps
    raw, sep, tail = spec.rpartition("#")
    if not sep or not tail.isdecimal():
        raw, tail = spec, None
    path = Path(raw)
    content = path.read_bytes()
    page_no = int(tail) if tail else None
    if path.suffix.lower() == ".pdf":
        if not page_no:
            raise ValueError("Provide an explicit PDF page number, e.g. deck.pdf#3")
        import pymupdf
        with pymupdf.open(stream=content, filetype="pdf") as doc:
            if not 1 <= page_no <= len(doc):
                raise ValueError(f"PDF page out of range: {spec}")
            pg = doc[page_no-1]
            zoom = width * 1.5 / pg.rect.width
            pix = pg.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False)
            im = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    else:
        if page_no is not None:
            raise ValueError("Page selection is only valid for PDFs")
        with Image.open(io.BytesIO(content)) as original:
            im = ImageOps.exif_transpose(original).convert("RGBA")
            canvas = Image.new("RGB", im.size, "white")
            canvas.paste(im, mask=im.getchannel("A"))
            im = canvas
    ratio = im.width / im.height
    target = (width, max(1, round(width / ratio)))
    return im.resize(target, Image.Resampling.LANCZOS), {
        "file": path.name, "pdf_page": page_no, "sha256": sha256(content).hexdigest(),
        "aspect_ratio": round(ratio, 4), "display_px": target
    }


def main():
    p = ArgumentParser(description=__doc__)
    p.add_argument("--pair", nargs=2, action="append", required=True, metavar=("REFERENCE", "DRAFT"))
    p.add_argument("--alternatives",action="store_true",help="同题两版平等排放，输出复看问题")
    p.add_argument("--keep",action="append",default=[],help="两个 PDF 页面均应出现的短语或数值，可多次指定")
    p.add_argument("--width", type=int, default=800, help="pixels per panel")
    p.add_argument("--output", type=Path, required=True, help="new PNG and matching JSON")
    args = p.parse_args()
    try:
        from PIL import Image, ImageDraw
        dst = args.output
        meta = dst.with_suffix(".json")
        if not 200 <= args.width <= 4096 or dst.suffix.lower() != ".png":
            raise ValueError("Use a panel width of 200–4096 and a .png output")
        if dst.exists() or meta.exists():
            raise ValueError("Choose a new output name for the PNG and JSON")
        if args.keep and not args.alternatives:p.error("--keep requires --alternatives")
        rows = []
        info = []
        for index, (a, b) in enumerate(args.pair, 1):
            left, ref = read_page(a, args.width)
            right, draft = read_page(b, args.width)
            if args.alternatives and abs(ref['aspect_ratio']-draft['aspect_ratio'])>.01:
                raise ValueError('同题候选应使用同样的画幅')
            if args.keep:
                import pymupdf,re,unicodedata
                def compact(t):return re.sub(r"\\s+","",unicodedata.normalize("NFKC",t))
                for tag,spec,item in [('A',a,ref),('B',b,draft)]:
                    if not item['pdf_page']:raise ValueError('核短语需提供 PDF#页码')
                    with pymupdf.open(spec.rpartition('#')[0]) as doc:
                        body=compact(doc[item['pdf_page']-1].get_text())
                    item['check_visually']=[q for q in args.keep if compact(q) not in body]
                    print(index,tag,'文本层未检出，查实图',item['check_visually'])
            rows.append((left, right, max(left.height, right.height)))
            info.append({"pair": index, "reference": ref, "draft": draft,
                         "aspect_difference": round(abs(ref["aspect_ratio"]-draft["aspect_ratio"]), 4)})
        width = args.width
        board = Image.new("RGB", (width*2+36, 12+sum(h+36 for _, _, h in rows)), "#e7edf3")
        draw = ImageDraw.Draw(board)
        top = 0
        for i, (left, right, h) in enumerate(rows, 1):
            for x, label, im in ((12, "A" if args.alternatives else "REFERENCE", left), (width+24, "B" if args.alternatives else "DRAFT", right)):
                draw.text((x, top+9), f"{i:02d}   {label}", fill="#184D79")
                board.paste(im, (x, top+26))
            top += h+36
        with dst.open("xb") as stream:
            board.save(stream, "PNG")
        with meta.open("x", encoding="utf8") as stream:
            json.dump(info, stream, ensure_ascii=False, indent=2)
        if args.alternatives:
            print('两版同题检查。先核同一事实、条件、单位及可读性。分别指出最容易回答的问题和最可能的误读。若只换位置，重做一个方案。按预先确定的主问题选，修正后复看。文本命中不代表语义正确。')
        else:print(f"{len(rows)} pairs, reference left, draft right. Review visually.")
    except (OSError, ValueError, ImportError) as exc:
        p.error(str(exc))


if __name__ == "__main__":
    main()
