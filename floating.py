"""Page-space positions and wrap intervals for floating drawings."""
from dataclasses import dataclass
from xml.etree import ElementTree as ET

WP = '{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}'
MC = '{http://schemas.openxmlformats.org/markup-compatibility/2006}'
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
WPS = '{http://schemas.microsoft.com/office/word/2010/wordprocessingShape}'


def select_drawings(root):
    """Unwrap one representation, retaining sibling order and textbox ownership."""
    for parent in root.iter():
        if not any(c.tag == MC+'AlternateContent' for c in parent):
            continue
        children = []
        for child in parent:
            if child.tag != MC+'AlternateContent':
                children.append(child)
                continue
            choice = next((c for c in child.findall(MC+'Choice') if c.find('.//'+W+'drawing') is not None), None)
            if choice is None:
                choice = child.find(MC+'Fallback')
            if choice is not None:
                children.extend(choice)
        parent[:] = children


def paragraph_runs(parent):
    for node in parent:
        if node.tag == W+'r':
            yield node
        elif node.tag not in (W+'pPr', W+'p', W+'del', W+'txbxContent', W+'drawing', W+'pict'):
            yield from paragraph_runs(node)


def points(node, key, default=0):
    return float(node.get(key, default*12700))/12700 if node is not None else default


@dataclass
class Float:
    anchor: ET.Element
    x: float
    y: float
    width: float
    height: float
    wrap: str
    distances: tuple
    behind: bool
    order: int
    wrap_scale: float

    @classmethod
    def locate(cls, anchor, layout, para_top, char_x, line_top,cell_frame=None):
        ext = anchor.find(WP+'extent')
        width, height = points(ext, 'cx'), points(ext, 'cy')
        wrap = next((n for n in anchor if n.tag.startswith(WP+'wrap')), None)
        mode = wrap.tag[len(WP+'wrap'):] if wrap is not None else 'None'
        distances = tuple(points(wrap, k, points(anchor, k)) for k in ('distL','distR','distT','distB'))
        horizontal = {'page': (0,layout.width), 'margin': (layout.page_left,layout.page_span),
                      'column': cell_frame or (layout.left,layout.span), 'character': (char_x,0),
                      'leftMargin': (0,layout.page_left), 'rightMargin': (layout.width-layout.right, layout.right)}
        vertical = {'page': (0,layout.height), 'margin': (layout.top,layout.height-layout.top-layout.bottom),
                    'paragraph': (para_top,0), 'line': (line_top,0),
                    'topMargin': (0,layout.top), 'bottomMargin': (layout.height-layout.bottom,layout.bottom)}
        even = len(layout.pages)%2 == 0
        horizontal['insideMargin'] = horizontal['rightMargin' if even else 'leftMargin']
        horizontal['outsideMargin'] = horizontal['leftMargin' if even else 'rightMargin']

        def axis(tag, frames, default, size):
            node = anchor.find(WP+tag)
            if node is None:return frames[default][0]
            origin, span = frames.get(node.get('relativeFrom'), frames[default])
            align = node.findtext(WP+'align')
            if align in ('inside', 'outside'):
                align = 'right' if (align=='inside') == even else 'left'
            if align in ('right','bottom'):return origin+span-size
            if align == 'center':return origin+(span-size)/2
            return origin+float(node.findtext(WP+'posOffset','0'))/12700

        if anchor.get('simplePos') in ('1','true'):
            simple = anchor.find(WP+'simplePos')
            x, y = points(simple,'x'), points(simple,'y')
        else:
            x = axis('positionH', horizontal, 'column', width)
            y = axis('positionV', vertical, 'paragraph', height)
        # The clearance rectangle, including its distances, is scaled to fit the page.
        # The graphic retains its DrawingML size.
        wrap_scale = min(1., layout.width/max(1.,width+distances[0]+distances[1]),
                         layout.height/max(1.,height+distances[2]+distances[3]))
        if mode != 'None':
            x = max(0., min(x,layout.width-(width+distances[1])*wrap_scale))
            y = max(0., min(y,layout.height-(height+distances[3])*wrap_scale))
        return cls(anchor,x,y,width,height,mode,distances,anchor.get('behindDoc') in ('1','true'),
                   int(anchor.get('relativeHeight',0)),wrap_scale)


def line_slots(floats, left, right, top, height):
    """Return usable horizontal spans and the earliest top with a usable span."""
    while True:
        blocked = []
        for obj in floats:
            if obj.wrap == 'None':continue
            dl, dr, dt, db = [v*obj.wrap_scale for v in obj.distances]
            bottom = obj.y+obj.height*obj.wrap_scale+db
            if top >= bottom-1e-6 or top+height <= obj.y-dt+1e-6:continue
            a,b = (left,right) if obj.wrap == 'TopAndBottom' else (obj.x-dl,obj.x+obj.width*obj.wrap_scale+dr)
            if b > left and a < right:
                blocked.append((max(left,a),min(right,b),bottom))
        spans = []
        cursor = left
        for a,b,_ in sorted(blocked):
            if a > cursor:spans.append((cursor,a))
            cursor = max(cursor,b)
        if right > cursor:spans.append((cursor,right))
        if spans or not blocked:return spans or [(left,right)], top
        top = min(bottom for _,_,bottom in blocked)


def vml_length(value):
    units = {'pt':1., 'px':.75, 'in':72., 'mm':72/25.4, 'cm':72/2.54}
    value = value.strip()
    unit = value[-2:]
    try:
        return float(value[:-2])*units[unit] if unit in units else float(value)
    except ValueError:
        return 0.


def convert_vml(root):
    """Map standalone legacy rectangles with an absolute textbox or picture to a drawing."""
    vml = '{urn:schemas-microsoft-com:vml}'
    pic_ns = '{http://schemas.openxmlformats.org/drawingml/2006/picture}'
    rel_ns = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
    for run in root.iter(W+'r'):
        for pict in run.findall(W+'pict'):
            for shape in list(pict):
                style = dict(part.split(':',1) for part in shape.get('style','').split(';') if ':' in part)
                if style.get('position') != 'absolute':continue
                box = shape.find(vml+'textbox')
                image = shape.find(vml+'imagedata')
                if box is None and image is None:continue
                width,height = [vml_length(style.get(k,'0')) for k in ('width','height')]
                size = {'cx':str(round(width*12700)), 'cy':str(round(height*12700))}
                raw_order = style.get('z-index','0').strip()
                order = int(raw_order) if raw_order.lstrip('+-').isdigit() else 0
                drawing = ET.Element(W+'drawing')
                anchor = ET.SubElement(drawing,WP+'anchor',behindDoc=str(int(order<0)),relativeHeight=str(order))
                for tag,axis,margin,default in [('positionH','horizontal','left','column'),('positionV','vertical','top','paragraph')]:
                    pos = ET.SubElement(anchor,WP+tag,relativeFrom=style.get('mso-position-'+axis+'-relative',default))
                    ET.SubElement(pos,WP+'posOffset').text = str(round(12700*vml_length(style.get('margin-'+margin,style.get(margin,'0')))))
                ET.SubElement(anchor,WP+'extent',size)
                wrap = shape.find('{urn:schemas-microsoft-com:office:word}wrap')
                mode = wrap.get('type','none') if wrap is not None else 'none'
                ET.SubElement(anchor,WP+'wrap'+{'topAndBottom':'TopAndBottom','square':'Square','tight':'Tight','through':'Through'}.get(mode,'None'))
                data = ET.SubElement(ET.SubElement(anchor,A+'graphic'),A+'graphicData')
                if box is not None:
                    obj = ET.SubElement(data,WPS+'wsp')
                    sp = ET.SubElement(obj,WPS+'spPr')
                    color = shape.get('fillcolor','').lstrip('#')
                    if len(color)==6 and shape.get('filled') not in ('f','false'):
                        ET.SubElement(ET.SubElement(sp,A+'solidFill'),A+'srgbClr',val=color)
                    txbx = ET.SubElement(obj,WPS+'txbx')
                    txbx.extend(box.findall(W+'txbxContent'))
                    bp = ET.SubElement(obj,WPS+'bodyPr')
                    for key,val in zip(('lIns','tIns','rIns','bIns'),box.get('inset','').split(',')):
                        if val:bp.set(key,str(round(vml_length(val)*12700)))
                else:
                    obj = ET.SubElement(data,pic_ns+'pic')
                    fill = ET.SubElement(obj,pic_ns+'blipFill')
                    ET.SubElement(fill,A+'blip',{rel_ns+'embed':image.get(rel_ns+'id','')})
                run.insert(list(run).index(pict),drawing)
