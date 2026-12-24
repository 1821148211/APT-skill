import re, math
from delivery_preflight import NS,object_text
from native_style import box_pt

def geometry_alerts(root, n):
    from template_guard import objects, object_identity
    from native_style import box_pt
    items=[]
    for node in objects(root):
        box=box_pt(node)
        if not box or box[1]<67:
            continue
        ident=object_identity(node).get('id')
        if node.tag.endswith('}sp') and not any(t.text for t in node.findall('.//a:t',NS)):
            continue
        if node.tag.split('}')[-1] not in ('pic','graphicFrame','sp'):
            continue
        trans=node.find('p:spPr/a:xfrm',NS)
        if trans is not None and int(trans.get('rot','0')):
            continue
        x,y,w,h=box
        if min(x,y)<-.25 or x+w>960.25 or y+h>540.25:
            yield dict(slide=n,shape=ident,kind='check_edges')
        for key,u,v,a,b in items:
            dx=min(x+w,u+a)-max(x,u)
            dy=min(y+h,v+b)-max(y,v)
            if dx>1 and dy>1:
                yield dict(slide=n,pair=[key,ident],kind='check_overlap',pt=[round(dx,1),round(dy,1)])
        items.append((ident,x,y,w,h))

def bad_format(fmt):
    # Ignore quoted literals, escaped glyphs and conditions. Digits 1–9 are literals.
    raw=re.sub(r'"[^"]*"|\\.|\[[^]]*\]','',fmt)
    return bool(re.search(r'[0#?]\.[0#?]*[1-9]',raw))

def anchor(b,edge):
    x,y,w,h=b
    return {'left':(x,y+h/2),'right':(x+w,y+h/2),'top':(x+w/2,y),'bottom':(x+w/2,y+h)}[edge]

def intersects(pair,r):
    # Liang-Barsky clipping against the interior of a single non-space glyph.
    (x,y),(u,v)=pair
    lo,hi=0.,1.
    for base,step,left,right in ((x,u-x,r[0],r[2]),(y,v-y,r[1],r[3])):
        if abs(step)<1e-8:
            if not left<base<right:return False
        else:
            a,b=sorted(((left-base)/step,(right-base)/step))
            lo=max(lo,a);hi=min(hi,b)
            if lo>=hi:return False
    return True

def picture_outline(node,box,images):
    """Only an unfilled, visible, axis-aligned rectangular locator inside one picture."""
    if (not box or min(box[2:])<=0 or (object_text(node) or '').strip()
            or node.find('p:spPr/a:noFill',NS) is None
            or node.find('p:spPr/a:ln/a:solidFill',NS) is None
            or node.find("p:spPr/a:prstGeom[@prst='rect']",NS) is None):
        return False
    xf=node.find('p:spPr/a:xfrm',NS)
    if xf is None or xf.get('rot','0')!='0':return False
    x,y,w,h=box
    return sum(a-.01<=x and b-.01<=y and x+w<=a+c+.01 and y+h<=b+d+.01
               for a,b,c,d in images if c*d>w*h)==1

