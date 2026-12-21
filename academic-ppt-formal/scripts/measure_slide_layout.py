"""List object IDs and compare saved top-level frames. Uses the standard library."""

import argparse
import re
from delivery_preflight import relationships
from hashlib import sha256
import json
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from check_pptx_style import presentation_slide_parts
from delivery_preflight import EMU_PER_PT, NS, object_identity, object_text
from strict_delivery import indexed_nodes, native_slide_layout, node_kind


def rectangle(node, layout):
    transform = next((part for path in ("p:spPr/a:xfrm", "p:xfrm", "p:grpSpPr/a:xfrm")
                      if (part := node.find(path, NS)) is not None), None)
    placeholder = node.find("p:nvSpPr/p:nvPr/p:ph", NS)
    if transform is None and placeholder is not None and layout is not None:
        idx = placeholder.get("idx", "0")
        for candidate in layout.findall(".//p:sp", NS):
            ph = candidate.find("p:nvSpPr/p:nvPr/p:ph", NS)
            if ph is not None and ph.get("idx", "0") == idx:
                transform = candidate.find("p:spPr/a:xfrm", NS)
                break
    if transform is None or int(transform.get("rot", "0")) % 21600000:
        return None
    off, ext = transform.find("a:off", NS), transform.find("a:ext", NS)
    if off is None or ext is None:
        return None
    return [round(int(part.get(key)) / EMU_PER_PT, 4) for part, key
            in ((off,"x"), (off,"y"), (ext,"cx"), (ext,"cy"))]


def read_page(root, layout):
    top = {node for node in root.find("p:cSld/p:spTree", NS)}
    entries = {}
    for shape_id, node in indexed_nodes(root).items():
        entries[shape_id] = {
            "shape_id": shape_id, "name": object_identity(node).get("name"),
            "kind": node_kind(node, layout), "text": object_text(node),
            "frame_pt": rectangle(node, layout) if node in top else None,
        }
    return entries


def compare(base, item):
    if base["frame_pt"] is None or item["frame_pt"] is None:
        raise ValueError("Missing flat frame. Use the rendered slide for group children or rotated objects.")
    x,y,w,h=base["frame_pt"]
    a,b,c,d=item["frame_pt"]
    if w<=0 or h<=0:
        raise ValueError("Choose a reference frame with positive width and height.")
    return {
        "reference": base["name"], "item": item["name"],
        "reference_size_pt": [w,h], "item_size_pt": [c,d],
        "item_width_as_pct_of_reference": round(100*c/w,3),
        "inset_pt": dict(left=round(a-x,3),right=round(x+w-a-c,3),top=round(b-y,3),bottom=round(y+h-b-d,3)),
        "item_top_minus_reference_bottom_pt": round(b-y-h,3),
        "item_left_minus_reference_right_pt": round(a-x-w,3),
    }


def palette(primary,pale=None):
    """Suggest legible variants without changing the source or any fixed shapes."""
    if not isinstance(primary,str) or not re.fullmatch(r'#?[0-9a-fA-F]{6}',primary):
        raise ValueError('--primary requires a six-digit RGB value')
    primary=primary.lstrip('#').upper()
    rgb=bytes.fromhex(primary)
    def mix(target,pct):
        return bytes(((100-pct)*v+pct*target+50)//100 for v in rgb)
    def luminance(c):
        linear=lambda u:u/12.92 if u<=.04045 else ((u+.055)/1.055)**2.4
        return sum(w*linear(u/255) for u,w in zip(c,(.2126,.7152,.0722)))
    if pale is not None and (not isinstance(pale,str) or not re.fullmatch(r'#?[0-9a-fA-F]{6}',pale)):
        raise ValueError('浅底色须为六位 RGB')
    if pale is None and primary=='184D79':pale='E6EFF5'
    light=bytes.fromhex(pale.lstrip('#')) if pale is not None else mix(255,90)
    if luminance(light)<.175:raise ValueError('浅底无法与深字形成足够对比，请复核原模板色号')
    def dark_for(bg):
        return next(c for c in (mix(0,p) for p in range(0,101,5))
                    if (bg+.05)/(luminance(c)+.05)>=4.5)
    values=dict(primary=rgb,band=dark_for(1),band_text=bytes.fromhex('FFFFFF'),
                pale=light,pale_text=dark_for(luminance(light)),heading=dark_for(1))
    return {k:'#'+c.hex().upper() for k,c in values.items()}


def template_palette(primary,pale=None,tones=None):
    """Resolve observed role colors before using a derived tone or a profile fallback."""
    from template_guard import PROFILE
    defaults=PROFILE['colors']
    if tones is None:tones={}
    if not isinstance(tones,dict):raise ValueError('tones 按正文作用提供色号')
    result=palette(primary,pale)
    result.update({name:'#'+defaults[key] for name,key in
                   [('body','ink'),('emphasis','red'),('summary','pale_gray'),('divider','divider')]})
    for k,v in tones.items():
        if k not in (set(result)-{'primary','pale'})|{'summary_text','frame','line','source'}:
            raise ValueError(f'未知色阶 {k}。主色和浅底分别用 primary、pale')
        if not isinstance(v,str) or not re.fullmatch(r'#?[0-9A-Fa-f]{6}',v):
            raise ValueError(f'{k} 需要六位 RGB 色号')
        result[k]='#'+v.lstrip('#').upper()
    for k,base in [('summary_text','body'),('source','body'),('frame','divider'),('line','band')]:
        result.setdefault(k,result[base])
    for bg,fg in [('band','band_text'),('pale','pale_text'),('summary','summary_text')]:
        if result[bg]==result[fg]:raise ValueError(f'{bg} 与 {fg} 同色，核模板实页')
    return result


def template_view(package,part,layout,master,primary):
    size=ET.fromstring(package.read('ppt/presentation.xml')).find('p:sldSz',NS)
    result=dict(size_pt=[round(int(size.get(k))/EMU_PER_PT,3) for k in ('cx','cy')],
                scope='Candidate geometry and base colors only. Check inherited, grouped, transformed and raster artwork against rendered pages.',
                layers={},theme={})
    if master:
        theme=next((p for kind,p,external in relationships(package,master).values()
                    if kind=='theme' and not external),None)
        if theme:
            scheme=ET.fromstring(package.read(theme)).find('.//a:clrScheme',NS)
            if scheme is not None:
                for slot in scheme:
                    if len(slot):
                        c=slot[0]
                        val=c.get('lastClr') if c.tag.endswith('sysClr') else c.get('val')
                        if val and re.fullmatch('[0-9A-Fa-f]{6}',val):
                            result['theme'][slot.tag.split('}')[-1]]='#'+val.upper()
    inherited=None
    for role,key in [('master',master),('layout',layout),('slide',part)]:
        if not key:continue
        root=ET.fromstring(package.read(key))
        rows=[]
        for node in root.find('p:cSld/p:spTree',NS):
            if node.tag.split('}')[-1] not in ('sp','pic','cxnSp','grpSp','graphicFrame'):continue
            ident=object_identity(node)
            if ident is None:continue
            ph=node.find('.//p:ph',NS)
            colors=set()
            for child in node.iter():
                typ=child.tag.split('}')[-1]
                if typ in ('srgbClr','schemeClr') and child.get('val'):
                    colors.add(('#' if typ=='srgbClr' else '')+child.get('val'))
            rows.append(dict(id=ident.get('id'),name=ident.get('name'),frame_pt=rectangle(node,inherited),
                             placeholder=ph.attrib if ph is not None else None,base_colors=sorted(colors),
                             text=object_text(node)[:48]))
        result['layers'][role]=rows
        inherited=root
    if primary:result['suggested']=palette(primary)
    return result


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("deck",type=Path)
    selection=parser.add_mutually_exclusive_group(required=True)
    selection.add_argument("--slide",type=int)
    selection.add_argument("--inventory",action="store_true",help="List IDs, source parts and text to help fill a prewritten contract.")
    parser.add_argument("--pair",action="append",type=int,nargs=2,metavar=("REFERENCE_ID","ITEM_ID"))
    parser.add_argument('--template',action='store_true',help='Inspect title/body/footer geometry and theme choices for one slide')
    parser.add_argument('--primary',help='Confirmed six-digit primary color for a proposed palette')
    args=parser.parse_args()
    if args.primary is not None and not args.template:
        parser.error('--primary needs --template')
    if args.template and (args.inventory or args.pair):
        parser.error('--template needs --slide without --inventory or --pair')
    if args.pair and args.inventory:
        parser.error("--pair needs --slide")
    try:
        with ZipFile(args.deck) as package:
            parts=presentation_slide_parts(package)
            if args.slide is not None and not 1<=args.slide<=len(parts):
                raise ValueError(f"Slide must be between 1 and {len(parts)}.")
            indexes=range(1,len(parts)+1) if args.inventory else [args.slide]
            pages=[]
            for index in indexes:
                part=parts[index-1]
                layout,master=native_slide_layout(package,part)
                if args.template:
                    output=template_view(package,part,layout,master,args.primary)
                    print(json.dumps(dict(slide=index,**output),ensure_ascii=False,indent=2))
                    return
                layout_xml=ET.fromstring(package.read(layout)) if layout else None
                entries=read_page(ET.fromstring(package.read(part)),layout_xml)
                if args.pair:
                    pages.append({"slide":index,"pairs":[compare(entries[a],entries[b]) for a,b in args.pair]})
                else:
                    pages.append({"slide":index,"layout_sha256":sha256(package.read(layout)).hexdigest() if layout else None,
                                  "master_sha256":sha256(package.read(master)).hexdigest() if master else None,
                                  "objects":list(entries.values())})
            output={"scope":"Saved inventory only. It does not approve roles or measure rendered ink.","slides":pages} if args.inventory else pages[0]
            print(json.dumps(output,ensure_ascii=False,indent=2))
    except (ValueError,KeyError,OSError,ET.ParseError) as error:
        parser.error(str(error))


if __name__=="__main__":
    main()
