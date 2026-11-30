"""Portable DOCX layout subset. Page coordinates and font sizes are in points."""
from copy import deepcopy
import base64
import json
import math
from enum import Enum
from typing import Optional
from pathlib import Path
import posixpath
import re
import unicodedata
import zipfile
from collections import Counter
from dataclasses import dataclass, replace
from xml.etree import ElementTree as ET
from floating import Float, WPS, convert_vml, line_slots, paragraph_runs, points, select_drawings
from svg_output import page_svg, element, text_node, save_svg

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
WP = '{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}'
NS = {'w':W[1:-1]}
# Printable ASCII advances measured from regular and bold 10 pt control runs.
WIDTHS = json.loads(Path(__file__).with_name('fallback_widths.json').read_text())
def advance(c,s):
    if 32 <= ord(c) <= 126:
        return WIDTHS['1' if s.bold else '0'][ord(c)-32] * s.size
    if unicodedata.combining(c):
        return 0.
    return s.size if unicodedata.east_asian_width(c) in 'WF' else s.size*.55

def val(e, key='val', default=None):
    return e.get(W+key,default) if e is not None else default

def num(e,key,default,div=1):
    return float(val(e,key,default))/div

def child(e, name):
    return e.find(W+name) if e is not None else None

def apply_props(style, props):
    if props is None:
        return style
    values = {}
    for key, member in [('b','bold'),('i','italic')]:
        e = child(props,key)
        if e is not None:
            values[member] = val(e,default='1') not in ('0','off','false')
    if child(props,'sz') is not None:
        values['size'] = max(1,num(child(props,'sz'),'val',22,2))
    c = val(child(props,'color'),'val','')
    if re.fullmatch('[a-fA-F0-9]{6}',c):
        values['color'] = '#'+c
    f = child(props,'rFonts')
    if f is not None:
        values['family'] = val(f,'eastAsia') or val(f,'ascii') or style.family
    return replace(style,**values)

@dataclass(frozen=True)
class Style:
    size:float=11
    family:str='sans-serif'
    color:str='#000000'
    bold:bool=False
    italic:bool=False

@dataclass
class Picture:
    url: str
    width: float
    height: float
    angle: float

    def transform(self, x, y):
        co, si = math.cos(self.angle), math.sin(self.angle)
        # Align the leftmost rotated corner with the inline origin.
        # The vertical translation stays at the unrotated line top.
        tx = x - min(0., self.width*co) - min(0., -self.height*si)
        return f'matrix({co} {si} {-si} {co} {tx} {y})'


@dataclass
class Item:
    text:str
    width:float
    height:float
    style:Style
    image:Optional[Picture]=None
    gap:float=0.

@dataclass
class Line:
    height:float
    items:list
    indent:float=0
    spacing:bool=False
    leading:float=0.0
    clearance:float=0.0
    cell_anchors:tuple=()

@dataclass
class TableCell:
    width: float
    lines: list
    shading: str
    left_pad: float
    borders: dict


@dataclass
class TableRow:
    cells: list
    heights: list
    top_border: float
    keep: bool


def enabled(node):
    return node is not None and val(node, default='1') not in ('false', '0', 'off')


class Break(Enum):
    PAGE = 'page'
    COLUMN = 'column'


def body_blocks(container):
    for node in container:
        if node.tag in (W+'p', W+'tbl'):
            yield node
        elif node.tag in (W+'sdt', W+'sdtContent', W+'customXml', W+'ins'):
            yield from body_blocks(node)


def sections(body):
    blocks = []
    for block in body_blocks(body):
        blocks.append(block)
        section = block.find('w:pPr/w:sectPr', NS) if block.tag == W+'p' else None
        if section is not None:
            yield blocks, section
            blocks = []
    yield blocks, child(body, 'sectPr')


def column_geometry(section, left, width):
    cols = child(section, 'cols')
    count = max(1, int(val(cols, 'num', 1)))
    if count == 1:
        return [(left, width)]
    definitions = cols.findall(W+'col')
    if val(cols, 'equalWidth') in ('0', 'false', 'off') and len(definitions) == count:
        sizes = [(num(col, 'w', 0, 20), num(col, 'space', 0, 20)) for col in definitions]
    else:
        gap = num(cols, 'space', 720, 20)
        size = (width - (count-1)*gap) / count
        sizes = [(size, gap)] * count if size > 0 else []
    if not sizes or any(size <= 0 for size, _ in sizes):
        return [(left, width)]
    result = []
    for size, gap in sizes:
        result.append((left, size))
        left += size + gap
    return result


class Layout:
    def __init__(self,z,previous_floats=None):
        self.z=z
        self.pages=[]
        self.notes=Counter()
        self.body=ET.fromstring(z.read('word/document.xml')).find(W+'body')
        select_drawings(self.body)
        convert_vml(self.body)
        self.anchor_ids = {a:i for i,a in enumerate(self.body.iter(WP+'anchor'))}
        self.previous_floats = previous_floats or {}
        self.earlier_floats = {}
        self.styles={}
        self.default=Style()
        self.base_p=None
        self.normal=None
        if 'word/styles.xml' in z.namelist():
            s=ET.fromstring(z.read('word/styles.xml'))
            self.styles={val(e,'styleId'):e for e in s.findall(W+'style')}
            self.default=apply_props(self.default,s.find('w:docDefaults/w:rPrDefault/w:rPr',NS))
            self.base_p=s.find('w:docDefaults/w:pPrDefault/w:pPr',NS)
            self.normal=next((k for k,v in self.styles.items() if val(v,'default')=='1' and val(v,'type')=='paragraph'),None)
        self.rels = self.part_relationships('word/document.xml')
        self.inherited_parts = {}
        self.pending_gap = 0.

    def part_relationships(self, part):
        z = self.z
        rels = {}
        folder, name = posixpath.split(part)
        rel_file = posixpath.join(folder, '_rels', name+'.rels')
        if rel_file in z.namelist():
            for rel in ET.fromstring(z.read(rel_file)):
                if rel.get('TargetMode')!='External':
                    tgt=rel.get('Target','')
                    rels[rel.get('Id')]=posixpath.normpath(posixpath.join(folder,tgt)).lstrip('/')
        return rels

    def configure(self, sect):
        size,mar=child(sect,'pgSz'),child(sect,'pgMar')
        self.width,self.height=num(size,'w',12240,20),num(size,'h',15840,20)
        self.page_left,self.right,self.top,self.bottom=[num(mar,k,1440,20) for k in ('left','right','top','bottom')]
        self.page_span=self.width-self.page_left-self.right
        if min(self.page_span,self.height-self.top-self.bottom)<=0:
            raise ValueError('Invalid DOCX page dimensions')
        grid = child(sect,'docGrid')
        self.line_grid = num(grid,'linePitch',0,20) if val(grid,'type') in ('lines','linesAndChars','snapToChars') else 0.
        self.columns = column_geometry(sect, self.page_left, self.page_span)
        self.parts = []
        for typ, offset in [('header', num(mar, 'header', 720, 20)),
                            ('footer', self.height - num(mar, 'footer', 720, 20))]:
            refs = sect.findall(W+typ+'Reference') if sect is not None else []
            ref = next((e for e in refs if val(e, 'type') == 'default'), None)
            if ref is not None:
                part = self.rels.get(ref.get(R+'id'))
                self.inherited_parts[typ] = None
                if part in self.z.namelist():
                    story = ET.fromstring(self.z.read(part))
                    select_drawings(story)
                    convert_vml(story)
                    self.inherited_parts[typ] = (story,self.part_relationships(part))
            part = self.inherited_parts.get(typ)
            if part is not None:
                self.parts.append((part, offset, typ))

    def document(self):
        for blocks, sect in sections(self.body):
            old_size = (self.width, self.height) if self.pages else None
            self.configure(sect)
            kind = val(child(sect, 'type'), default='nextPage')
            if kind == 'continuous' and old_size == (self.width, self.height):
                self.start_columns(max(self.y, self.used_bottom))
            else:
                if self.pages and ((kind == 'oddPage' and len(self.pages)%2 == 1) or
                                   (kind == 'evenPage' and len(self.pages)%2 == 0)):
                    self.new_page()
                self.new_page()
            self.blocks(blocks)

    def start_columns(self, top):
        self.column = 0
        self.column_top = self.used_bottom = self.y = top
        self.left, self.span = self.columns[0]
        self.pending_gap = 0.

    def next_column(self):
        if self.column + 1 == len(self.columns):
            self.new_page()
        else:
            self.used_bottom = max(self.used_bottom, self.y)
            self.column += 1
            self.left, self.span = self.columns[self.column]
            self.y = self.column_top
            self.pending_gap = 0.

    def chain(self,ident):
        nodes=[]
        seen=set()
        while ident in self.styles and ident not in seen:
            seen.add(ident)
            node=self.styles[ident]
            nodes.append(node)
            ident=val(child(node,'basedOn'))
        return reversed(nodes)

    def new_page(self):
        if self.pages:self.finish_floats()
        self.floats = []
        self.float_layers = []
        self.root=page_svg(self.width,self.height)
        self.glyphs=[]
        self.pages.append((self.root,self.glyphs))
        self.start_columns(self.top)
        for (part, rels),offset,typ in self.parts:
            document_rels, self.rels = self.rels, rels
            try:
                paragraphs = [(p,[line for line in self.lines(p,self.page_span) if isinstance(line,Line)])
                              for p in part.findall(W+'p')]
                if typ == 'footer':
                    offset -= sum(line.height for _,lines in paragraphs for line in lines)
                for p,lines in paragraphs:
                    for run in paragraph_runs(p):
                        for anchor in run.findall(W+'drawing/'+WP+'anchor'):
                            self.place_float(anchor,offset,self.page_left,offset)
                    for line in lines:
                        self.paint(line,self.page_left,offset)
                        offset += line.height
            finally:
                self.rels = document_rels

        for index,(number,obj) in self.previous_floats.items():
            if number == len(self.pages):
                self.add_float(obj,index)

    def drawing(self,e,s,dimensions=None):
        ext=e.find('.//'+WP+'extent')
        blip=e.find('.//'+A+'blip')
        if (dimensions is not None or ext is not None) and blip is not None:
            p=self.rels.get(blip.get(R+'embed'),'')
            mime={'png':'image/png','jpg':'image/jpeg','jpeg':'image/jpeg','gif':'image/gif'}.get(p.rpartition('.')[2].lower())
            if mime and p in self.z.namelist():
                url='data:'+mime+';base64,'+base64.b64encode(self.z.read(p)).decode()
                width, height = dimensions or (points(ext,'cx'),points(ext,'cy'))
                xfrm = e.find('.//{http://schemas.openxmlformats.org/drawingml/2006/picture}spPr/'+A+'xfrm')
                angle = math.radians(float(xfrm.get('rot', 0))/60000) if xfrm is not None else 0.
                picture = Picture(url, width, height, angle)
                co, si = abs(math.cos(angle)), abs(math.sin(angle))
                return Item('', width*co+height*si, width*si+height*co, s, picture)
        if dimensions is None:
            self.notes['unsupportedDrawing']+=1

    def place_float(self, anchor, para_top, char_x, line_top,cell_frame=None):
        index = self.anchor_ids.get(anchor)
        if index in self.previous_floats:return
        obj = Float.locate(anchor, self, para_top, char_x, line_top,cell_frame)
        if (cell_frame is None and index is not None and obj.wrap != 'None' and obj.y-obj.distances[2] < para_top-1e-5
                and obj.y+obj.height+obj.distances[3] > self.column_top and para_top > self.column_top):
            self.earlier_floats[index] = (len(self.pages),obj)
        self.add_float(obj,index,body_wrap=cell_frame is None)

    def add_float(self,obj,index,body_wrap=True):
        if body_wrap:self.floats.append(obj)
        page, glyphs = self.root, self.glyphs
        layer = ET.Element('g')
        self.root, self.glyphs = layer, []
        try:
            self.paint_float(obj)
            self.float_layers.append((obj, layer, self.glyphs, -1 if index is None else index))
        finally:
            self.root, self.glyphs = page, glyphs

    def paint_float(self, obj):
        anchor = obj.anchor
        data = anchor.find(A+'graphic/'+A+'graphicData')
        if data is not None:
            for node in data:
                self.paint_object(node,obj.x,obj.y,1.,1.,obj.width,obj.height)
        if not len(self.root):
            self.notes['unsupportedFloatingContent'] += 1

    def paint_object(self, node, origin_x, origin_y, sx, sy, outer_width, outer_height):
        kind = node.tag.rsplit('}',1)[-1]
        if kind in ('wgp','grpSp'):
            xf = node.find('{*}grpSpPr/'+A+'xfrm')
        else:
            xf = node.find('{*}spPr/'+A+'xfrm')
        off = xf.find(A+'off') if xf is not None else None
        ext = xf.find(A+'ext') if xf is not None else None
        x = origin_x + points(off,'x')*sx
        y = origin_y + points(off,'y')*sy
        width = points(ext,'cx',outer_width/sx)*sx
        height = points(ext,'cy',outer_height/sy)*sy
        angle = math.radians(float(xf.get('rot',0))/60000) if xf is not None else 0.
        flip_x = xf is not None and xf.get('flipH') in ('1','true')
        flip_y = xf is not None and xf.get('flipV') in ('1','true')
        parent = self.root
        start = len(self.glyphs)
        if angle or flip_x or flip_y:
            co, si = math.cos(angle), math.sin(angle)
            a, b = (-co,-si) if flip_x else (co,si)
            c, d = (si,-co) if flip_y else (-si,co)
            cx, cy = x+width/2, y+height/2
            tx, ty = cx-a*cx-c*cy, cy-b*cx-d*cy
            self.root = element(parent,'g',transform=f'matrix({a} {b} {c} {d} {tx} {ty})')
        try:
            self.paint_object_contents(node,kind,xf,x,y,width,height)
        finally:
            self.root = parent
        if angle or flip_x or flip_y:
            for glyph in self.glyphs[start:]:
                gx, gy = glyph[1:3]
                glyph[1:3] = (a*gx+c*gy+tx, b*gx+d*gy+ty)

    def paint_object_contents(self,node,kind,xf,x,y,width,height):
        if kind in ('wgp','grpSp'):
            child_off = xf.find(A+'chOff') if xf is not None else None
            child_ext = xf.find(A+'chExt') if xf is not None else None
            sx = width/(points(child_ext,'cx') or width or 1)
            sy = height/(points(child_ext,'cy') or height or 1)
            if sx and sy:
                for child_node in node:
                    if child_node.tag.rsplit('}',1)[-1] in ('pic','wsp','wgp','grpSp'):
                        self.paint_object(child_node,x-points(child_off,'x')*sx,y-points(child_off,'y')*sy,
                                          sx,sy,width,height)
            return
        if kind not in ('wsp','pic'):return
        box = node.find(WPS+'txbx/'+W+'txbxContent')
        sp = node.find('{*}spPr')
        image_source = node if kind == 'pic' else sp
        item = None
        if image_source is not None and image_source.find('{*}blipFill/'+A+'blip') is not None:
            item = self.drawing(image_source,self.default,(width,height))
        if item:
            picture = item.image
            crop = node.find('.//'+A+'srcRect')
            if crop is not None:
                left,top,right,bottom = [float(crop.get(k,0))/100000 for k in ('l','t','r','b')]
                if 1-left-right>0 and 1-top-bottom>0:
                    viewport = element(self.root,'svg',x=x,y=y,width=width,height=height,
                                       viewBox=f'{left} {top} {1-left-right} {1-top-bottom}',
                                       preserveAspectRatio='none',overflow='hidden')
                    element(viewport,'image',width=1,height=1,href=picture.url,preserveAspectRatio='none')
            else:
                element(self.root,'image',x=x,y=y,width=width,height=height,href=picture.url,preserveAspectRatio='none')
        if sp is not None and not item:
            fill = sp.find(A+'solidFill/'+A+'srgbClr') if sp is not None else None
            stroke = sp.find(A+'ln/'+A+'solidFill/'+A+'srgbClr') if sp is not None else None
            geom = sp.find(A+'prstGeom') if sp is not None else None
            kind = geom.get('prst', 'rect') if geom is not None else 'rect'
            if fill is not None or stroke is not None:
                attrs = {'fill':'#'+fill.get('val') if fill is not None else 'none',
                         'stroke':'#'+stroke.get('val') if stroke is not None else 'none',
                         'stroke_width':points(sp.find(A+'ln'),'w',1)}
                if kind == 'ellipse':
                    element(self.root,'ellipse',cx=x+width/2,cy=y+height/2,
                            rx=width/2,ry=height/2,**attrs)
                elif kind in ('line','straightConnector1'):
                    element(self.root,'line',x1=x,y1=y,x2=x+width,y2=y+height,**attrs)
                elif kind == 'rect':
                    element(self.root,'rect',x=x,y=y,width=width,height=height,**attrs)
                else:self.notes['floatingShapeGeometry'] += 1
        if box is not None:
            props = node.find(WPS+'bodyPr')
            left, right = points(props,'lIns',7.2), points(props,'rIns',7.2)
            top = y+points(props,'tIns',3.6)
            # A 47 pt inset-free box fits five 11 pt CJK glyphs; 46.9 fits four.
            span = max(1., width-left-right+8.)
            gap = 0.
            for para in box.findall(W+'p'):
                for line in self.lines(para, span, textbox=True):
                    if not isinstance(line, Line):continue
                    if line.spacing:
                        gap = max(gap, line.height)
                    else:
                        top += gap
                        gap = 0.
                        self.paint(line,x+left,top)
                        top += line.height

    def finish_floats(self):
        back, front = [], []
        for obj, layer, glyphs, _ in sorted(self.float_layers, key=lambda item:(item[0].order,item[3])):
            (back if obj.behind else front).append((layer,glyphs))
        self.root[1:1] = [layer for layer,_ in back]
        self.root.extend(layer for layer,_ in front)
        self.glyphs[:0] = [g for _,records in back for g in records]
        self.glyphs.extend(g for _,records in front for g in records)

    def lines(self,p,span,body=False,textbox=False,continuation=False):
        props=child(p,'pPr')
        styles=list(self.chain(val(child(props,'pStyle')) or self.normal))
        pp=[self.base_p]+[child(s,'pPr') for s in styles]+[props]
        fmt={}
        for node in pp:
            if node is not None:
                for k in node:
                    fmt.setdefault(k.tag,{}).update(k.attrib)
        def attr(tag,key,fallback):
            return fmt.get(W+tag,{}).get(W+key,fallback)
        s=self.default
        for st in styles:
            s=apply_props(s,child(st,'rPr'))
        left=float(attr('ind','left',0))/20
        right=float(attr('ind','right',0))/20
        first=(float(attr('ind','firstLine',0))-float(attr('ind','hanging',0)))/20
        tabs=p.findall('w:pPr/w:tabs/w:tab',NS)
        tab_settings=sorted((num(tab,'pos',0,20),val(tab),val(tab,'leader')) for tab in tabs)
        align=attr('jc','val','left')
        before=float(attr('spacing','before',0))/20
        after=float(attr('spacing','after',0))/20
        rule=attr('spacing','lineRule','auto')
        lineval=float(attr('spacing','line',240))
        result=[]
        saw_column_break = False
        column = self.column
        if continuation:
            first = before = 0.
        if not continuation and W+'pageBreakBefore' in fmt and attr('pageBreakBefore','val','1') not in ('0','false','off'):
            if body:
                self.new_page()
                column = self.column
                span = self.span
            else:result.append(Break.PAGE)
        if before:result.append(Line(before,[],spacing=True))
        current=[]
        x=0
        if body and self.floats and self.y >= self.height-self.bottom:
            self.fit(s.size*1.4)
            column, span = self.column, self.span
        line_top = self.y + max(before, self.pending_gap) if body else 0.
        # Resolve anchors before breaking their owning paragraph. A float can affect text
        # before its run, and later paragraphs on the same page.
        if body and p.find('.//'+WP+'anchor') is not None:
            first_height = lineval/20 if rule == 'exact' else s.size*1.4
            if self.fit(max(before,self.pending_gap)+first_height):
                column, span = self.column, self.span
                line_top = self.y
            cursor = self.left+left+first
            for run in paragraph_runs(p):
                rs = apply_props(s, child(run,'rPr'))
                for node in run:
                    if node.tag == W+'drawing':
                        anchor = node.find(WP+'anchor')
                        if anchor is not None:
                            paragraph_anchor = line_top + (rs.size*1.4 if cursor > self.left+left+first else 0)
                            self.place_float(anchor,paragraph_anchor,cursor,line_top)
                    elif node.tag == W+'t':
                        cursor += sum(advance(c,rs) for c in node.text or '')
        wrap = body and any(obj.wrap != 'None' for obj in self.floats)
        slots = []
        slot = 0
        clearance = 0.
        def prepare_slots(height):
            nonlocal line_top, slots, slot, x, clearance
            left_edge = self.left + left + first
            spans, top = line_slots(self.floats, left_edge, self.left+span-right, line_top, height)
            if top > line_top:
                clearance = top-line_top
                line_top = top
            slots = [(a-left_edge,b-left_edge) for a,b in spans]
            slot = 0
            x = 0
        def flush(wrapped=False):
            nonlocal current,x,first,line_top,slots,clearance
            natural=max((item.height for item in current),default=s.size*1.4)
            h=natural*lineval/240 if rule=='auto' else lineval/20
            if rule=='atLeast':h=max(h,natural)
            if (body or textbox) and self.line_grid > 0 and rule=='auto' and attr('snapToGrid','val','1') not in ('0','off','false'):
                h = max(h, math.ceil((h-1.2)/self.line_grid-1e-8)*self.line_grid)
            for i,item in enumerate(current):
                if item.text != '\t' or not tab_settings:
                    continue
                leading=sum(v.width for v in current[:i])
                stop=next((v for v in tab_settings if v[0]>leading+left+first),None)
                if stop:
                    target,kind,leader=stop
                    trailing=0.
                    for v in current[i+1:]:
                        if v.text=='\t':break
                        trailing+=v.width
                    width=max(0,target-left-first-leading-(trailing if kind=='right' else trailing/2 if kind=='center' else 0))
                    x+=width-item.width
                    item.width=width
                    if leader=='dot':item.text='leader'
            indent=left+first
            free=max(0,span-indent-right-x)
            if textbox and wrapped and align in ('both','distribute') and len(current)>1:
                for item in current[1:]:
                    item.gap += free/(len(current)-1)
            if align=='center':indent+=free/2
            if align in ('right','end'):indent+=free
            leading = (h-natural)/2
            if textbox and rule == 'exact':
                # Tall fixed lines keep the descent; short ones compress the baseline.
                if h >= natural:
                    leading = 0.
                else:
                    size = max((i.style.size for i in current),default=s.size)
                    leading = .34*size*(h/natural-1)
            result.append(Line(max(1,h),current,indent,leading=leading,clearance=clearance))
            clearance = 0.
            line_top += max(1,h)
            slots = []
            current=[];x=0;first=0
        for run in paragraph_runs(p):
            rp=child(run,'rPr')
            rs=s
            for st in self.chain(val(child(rp,'rStyle'))):
                rs=apply_props(rs,child(st,'rPr'))
            rs=apply_props(rs,rp)
            for node in run:
                if node.tag in (W+'br',W+'cr'):
                    kind = val(node, 'type')
                    if kind == 'column':
                        saw_column_break = True
                        if body and column+1 < len(self.columns):
                            if current:flush()
                            result.append(Break.COLUMN)
                            column += 1
                            span = self.columns[column][1]
                    else:
                        flush()
                        if kind == 'page':result.append(Break.PAGE)
                    continue
                if node.tag==W+'drawing':
                    if node.find(WP+'anchor') is not None:continue
                    im=self.drawing(node,rs);items=[im] if im else []
                elif node.tag==W+'tab':
                    items=[Item('\t',(0 if tab_settings else 36-x%36),rs.size*1.4,rs)]
                elif node.tag==W+'t' or (node.tag==W+'instrText' and (node.text or '').strip()=='PAGE' and not list(p.iter(W+'t'))):
                    items=[]
                    tracking = num(child(rp,'spacing'),'val',0,20) if textbox else 0.
                    for c in (str(len(self.pages)) if node.tag==W+'instrText' else node.text or ''):
                        items.append(Item(c,advance(c,rs)+tracking,rs.size*1.4,rs))
                else:continue
                for item in items:
                    if wrap:
                        if not slots:prepare_slots(item.height)
                        while True:
                            start,end = slots[slot]
                            at = max(x,start)
                            if at+item.width <= end+1e-7 or (item.text == ' ' and at < end):break
                            if slot+1 < len(slots):
                                slot += 1
                            elif current:
                                carry = None
                                if item.text in ('、','。','，','；','！','？','：','）','》','」','』') and len(current)>1:
                                    carry = current.pop()
                                    x -= carry.width+carry.gap
                                flush()
                                prepare_slots(item.height)
                                if carry:
                                    carry.gap = slots[0][0]
                                    current.append(carry)
                                    x = carry.gap+carry.width
                            else:
                                # A glyph wider than every remaining strip must still make progress.
                                break
                        item.gap = at-x
                        x = at
                    elif x and x+item.width>span-left-right-first:
                        cut = len(current)
                        if textbox and item.text.isascii() and item.text.isalnum():
                            while cut and current[cut-1].text.isascii() and current[cut-1].text.isalnum():
                                cut -= 1
                        carry = current[cut:] if cut else []
                        if carry and carry[0].text.isdigit() and not current[cut-1].text.isspace():
                            carry = []
                        if carry:
                            del current[cut:]
                            x -= sum(v.width for v in carry)
                        flush(wrapped=True)
                        current.extend(carry)
                        x = sum(v.width for v in carry)
                    current.append(item);x+=item.width
        if current or not saw_column_break or (result and result[-1] is Break.PAGE):
            flush()
        if after:result.append(Line(after,[],spacing=True))
        return result

    def paint(self,line,x,top):
        x+=line.indent
        for item in line.items:
            x+=item.gap
            s=item.style
            y=top+line.height-line.leading-0.34*s.size
            if item.image:
                picture = item.image
                placement = {'transform': picture.transform(x, top)} if picture.angle else {'x': x, 'y': top}
                element(self.root, 'image', width=picture.width, height=picture.height, href=picture.url,
                        preserveAspectRatio='none', **placement)
            elif item.text=='leader':
                step=max(1.,advance('.',s))
                for k in range(int(item.width/step)):
                    dx=x+k*step
                    text_node(self.root,'.',dx,y,s.family,s.size,s.color)
                    self.glyphs.append([46,dx,y,step,item.height])
            elif item.text!='\t':
                text_node(self.root,item.text,x,y,s.family,s.size,s.color,s.bold,s.italic)
                self.glyphs.append([ord(item.text),x,y,item.width,item.height])
            x+=item.width

    def fit(self,h):
        moved = False
        while self.y+h > self.height-self.bottom+0.001 and (self.y > self.column_top or self.column_top > self.top):
            self.next_column()
            moved = True
        return moved

    def table_row(self, row, widths, borders, index, last):
        cells = []
        nodes = row.findall(W+'tc')
        col = 0
        for cell_index, cell in enumerate(nodes):
            props = child(cell, 'tcPr')
            span = max(1, int(val(child(props, 'gridSpan'), default='1')))
            width = sum(widths[col:col+span]) or self.span/len(nodes)
            col += span
            margin = child(props, 'tcMar')
            left, right, top, bottom = [num(child(margin, side), 'w', 0, 20)
                                        for side in ('left', 'right', 'top', 'bottom')]
            lines = []
            for para in cell.findall(W+'p'):
                para_lines = [line for line in self.lines(para,max(1,width-left-right)) if isinstance(line,Line)]
                first = next((line for line in para_lines if not line.spacing),None)
                if first is not None:
                    first.cell_anchors = tuple(anchor for run in paragraph_runs(para)
                                               for anchor in run.findall(W+'drawing/'+WP+'anchor'))
                lines.extend(para_lines)
            if top:lines.insert(0, Line(top, []))
            if bottom:lines.append(Line(bottom, []))
            if cell.find(W+'tbl') is not None:self.notes['nestedTable'] += 1
            sides = {}
            inherited = {'top': 'insideH' if index else 'top', 'bottom': 'bottom' if last else 'insideH',
                         'left': 'insideV' if cell_index else 'left',
                         'right': 'right' if cell_index+1 == len(nodes) else 'insideV'}
            for side, fallback in inherited.items():
                edge = child(child(props, 'tcBorders'), side)
                if edge is None:edge = child(borders, fallback)
                if edge is not None and val(edge) not in ('nil', 'none'):
                    color = val(edge, 'color', 'auto')
                    sides[side] = (num(edge, 'sz', 4, 8),
                                   '#'+color if re.fullmatch('[a-fA-F0-9]{6}', color) else 'black')
            cells.append(TableCell(width, lines, val(child(props, 'shd'), 'fill', ''), left, sides))
        count = max(1, max((len(cell.lines) for cell in cells), default=0))
        heights = [max((cell.lines[i].height for cell in cells if i < len(cell.lines)), default=12)
                   for i in range(count)]
        top_border = max((cell.borders.get('top', (0,))[0] for cell in cells), default=0)
        heights[0] += top_border
        props = child(row, 'trPr')
        return TableRow(cells, heights, top_border, enabled(child(props, 'cantSplit')))

    def paint_row_slice(self, row, index):
        height = row.heights[index]
        x, y = self.left, self.y
        for cell in row.cells:
            right, bottom = x + cell.width, y + height
            if re.fullmatch('[a-fA-F0-9]{6}', cell.shading):
                element(self.root, 'rect', x=x, y=y, width=cell.width, height=height, fill='#'+cell.shading)
            edges = {'left': (x,y,x,bottom), 'right': (right,y,right,bottom)}
            if index == 0:edges['top'] = (x,y,right,y)
            if index+1 == len(row.heights):edges['bottom'] = (x,bottom,right,bottom)
            for side, coords in edges.items():
                if side in cell.borders:
                    weight, color = cell.borders[side]
                    x1,y1,x2,y2 = coords
                    element(self.root, 'line', x1=x1, y1=y1, x2=x2, y2=y2, stroke=color, stroke_width=weight)
            if index < len(cell.lines):
                line = cell.lines[index]
                top = y+(row.top_border if index == 0 else 0)
                left = x+cell.left_pad
                for anchor in line.cell_anchors:
                    self.place_float(anchor,top,left,top,cell_frame=(left,cell.width-cell.left_pad))
                    if anchor.find(WP+'wrapNone') is None:self.notes['cellWrapApproximation'] += 1
                self.paint(line,left,top)
            x = right
        self.y += height

    def table(self, table):
        widths = [num(c, 'w', 0, 20) for c in table.findall('w:tblGrid/w:gridCol', NS)]
        props = child(table, 'tblPr')
        pref = child(props, 'tblW')
        desired = num(pref, 'w', 0, 20) if val(pref, 'type') == 'dxa' else self.span
        total = sum(widths)
        if total and desired > 0:widths = [w*desired/total for w in widths]
        nodes = table.findall(W+'tr')
        # Repeat a sole marked first row. Marking two rows disables repetition.
        marked = [i for i, row in enumerate(nodes) if enabled(row.find('w:trPr/w:tblHeader', NS))]
        header = None
        for index, node in enumerate(nodes):
            if not node.findall(W+'tc'):continue
            row = self.table_row(node, widths, child(props, 'tblBorders'), index, index+1 == len(nodes))
            row_height = sum(row.heights)
            for i, height in enumerate(row.heights):
                capacity = self.height-self.top-self.bottom
                need = row_height if i == 0 and row.keep and row_height <= capacity else height
                if self.fit(need) and (index or i):
                    remaining = self.height-self.bottom-self.y
                    if header and sum(header.heights)+need <= remaining:
                        for j in range(len(header.heights)):
                            self.paint_row_slice(header, j)
                    elif header is None and i == 0 and need+4.5 <= remaining:
                        # Leave this inset before the first ordinary row on a continuation.
                        self.y += 4.5
                self.paint_row_slice(row, i)
            if index == 0 and marked == [0]:
                header = row

    def flow_across_regions(self, paragraph, lines):
        """Rebreak the unpainted text when a page or column ends beside a float."""
        wraps = any(obj.wrap != 'None' for obj in self.floats)
        if not wraps or any(not isinstance(line,Line) for line in lines):
            return lines
        runs = list(paragraph_runs(paragraph))
        if any(n.tag not in (W+'t',W+'rPr') for run in runs for n in run):
            return lines
        visible = [line for line in lines if not line.spacing]
        if len(visible)<2:return lines
        used = self.y
        gap = self.pending_gap
        fits = 0
        for line in lines:
            if line.spacing:
                gap = max(gap,line.height)
                continue
            used += gap+line.clearance+line.height
            gap = 0.
            if used > self.height-self.bottom+.001:break
            fits += 1
        if fits == len(visible):return lines
        widow = paragraph.find('w:pPr/w:widowControl',NS)
        if widow is None or enabled(widow):
            if len(visible)-fits == 1 and fits>=2:fits -= 1
            if fits == 1 and self.y > self.column_top:fits = 0
        if fits == 0:
            if self.y <= self.column_top:return lines
            self.next_column()
            return self.lines(paragraph,self.span,body=True)
        # Carry whole runs and their formatting forward, trimming only painted characters.
        skip = sum(len(line.items) for line in visible[:fits])
        tail = deepcopy(paragraph)
        for run in paragraph_runs(tail):
            for node in run.findall(W+'t'):
                word = node.text or ''
                drop = min(skip,len(word))
                node.text = word[drop:]
                skip -= drop
        for line in lines:
            if line.spacing:
                self.pending_gap = max(self.pending_gap,line.height)
                continue
            self.y += self.pending_gap+line.clearance
            self.pending_gap = 0.
            self.paint(line,self.left,self.y)
            self.y += line.height
            fits -= 1
            if not fits:break
        self.next_column()
        return self.lines(tail,self.span,body=True,continuation=True)

    def blocks(self,node):
        for block in node:
            if block.tag==W+'p':
                if block.find('.//'+W+'fldChar') is not None and not any(block.iter(W+'t')) and not any((n.text or '').strip()=='PAGE' for n in block.iter(W+'instrText')):
                    continue
                lines = self.lines(block,self.span,body=True)
                lines = self.flow_across_regions(block,lines)
                for line in lines:
                    if line is Break.PAGE:
                        self.new_page()
                    elif line is Break.COLUMN:
                        self.next_column()
                    elif line.spacing:
                        self.pending_gap=max(self.pending_gap,line.height)
                    else:
                        gap=self.pending_gap
                        self.pending_gap=0
                        needed = gap+line.height
                        if self.y > self.column_top:needed += line.clearance
                        if not self.fit(needed):self.y += gap+line.clearance
                        self.paint(line,self.left,self.y)
                        self.y+=line.height
            elif block.tag==W+'tbl':
                self.y+=self.pending_gap
                self.pending_gap=0
                self.table(block)

def render_docx(path,dest):
    with zipfile.ZipFile(path) as z:
        layout=Layout(z)
        layout.document()
        if layout.earlier_floats:
            # Page-relative drawings may displace paragraphs that precede their anchor run.
            layout = Layout(z,layout.earlier_floats)
            layout.document()
        layout.finish_floats()
    pages=[]
    for i,(root,glyphs) in enumerate(layout.pages,1):
        image=f'page-{i}.svg'
        save_svg(root,dest/image)
        pages.append(dict(page=i,width=float(root.get('width')),height=float(root.get('height')),image=image,glyphs=glyphs))
    return dict(engine='portable-flow',glyphFields=['codepoint','x','y','advance','heightHint'],
                skipped=dict(layout.notes),pages=pages)
