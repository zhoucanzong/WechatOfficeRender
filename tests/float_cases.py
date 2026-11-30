"""Editable anchor variants sharing the same body text and image."""
from pathlib import Path
import re
import zipfile

WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'
SOURCE = Path(__file__).resolve().parents[1]/'validation/odd-docx/docx/flag-anchor.docx'
BOX = (f'<a:graphicData uri="{WPS}"><wps:wsp xmlns:wps="{WPS}"><wps:cNvSpPr txBox="1"/>'
       '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="508000"/></a:xfrm>'
       '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFCCAA"/></a:solidFill></wps:spPr>'
       '<wps:txbx><w:txbxContent><w:p><w:r><w:t>BOX-文字</w:t></w:r></w:p></w:txbxContent></wps:txbx>'
       '<wps:bodyPr anchor="t"/></wps:wsp></a:graphicData>')


def make_case(dest, mode='Square', side='bothSides', box=False, horizontal=None, vertical=None,
              behind=False, props='', polygon='', edits=()):
    with zipfile.ZipFile(SOURCE) as src, zipfile.ZipFile(dest, 'w', zipfile.ZIP_DEFLATED) as target:
        for name in src.namelist():
            data = src.read(name)
            if name == 'word/document.xml':
                xml = data.decode()
                wrap = f'<wp:wrap{mode}'
                if mode in ('Square', 'Tight', 'Through'):
                    wrap += f' wrapText="{side}"'
                wrap += ('>'+polygon+f'</wp:wrap{mode}>') if polygon else '/>'
                xml = xml.replace('<wp:wrapSquare wrapText="bothSides"/>', wrap)
                if behind:xml = xml.replace('behindDoc="0"', 'behindDoc="1"')
                for axis, value in [('H', horizontal), ('V', vertical)]:
                    if value:
                        rel, kind, arg = value
                        xml = re.sub(f'<wp:position{axis} .*?</wp:position{axis}>',
                                     f'<wp:position{axis} relativeFrom="{rel}"><wp:{kind}>{arg}</wp:{kind}></wp:position{axis}>', xml)
                if box:
                    xml = re.sub('<a:graphicData .*?</a:graphicData>', BOX.replace('anchor="t"', props or 'anchor="t"'), xml)
                for old,new in edits:
                    if old not in xml:raise ValueError(f'Missing fixture text {old!r}')
                    xml = xml.replace(old,new)
                data = xml.encode()
            target.writestr(name, data)


TRIANGLE = ('<wp:wrapPolygon edited="1"><wp:start x="0" y="0"/><wp:lineTo x="21600" y="21600"/>'
            '<wp:lineTo x="0" y="21600"/><wp:lineTo x="0" y="0"/></wp:wrapPolygon>')
NEGATIVE = dict(horizontal=('page','posOffset','-127000'),vertical=('paragraph','posOffset','-1270000'))
ABOVE = dict(horizontal=('margin','posOffset','0'),vertical=('page','posOffset','520700'))
OFF = [('<a:off x="0" y="0"/>','<a:off x="254000" y="127000"/>')]
SMALL = [('<a:ext cx="1270000" cy="508000"/>','<a:ext cx="635000" cy="254000"/>')]
CASES = {
    'square': {}, 'left': dict(side='left'), 'right': dict(side='right'), 'largest': dict(side='largest'),
    'tight-triangle': dict(mode='Tight',polygon=TRIANGLE), 'through-triangle':dict(mode='Through',polygon=TRIANGLE),
    'none':dict(mode='None'), 'top-bottom':dict(mode='TopAndBottom'), 'box':dict(box=True),
    'back-box':dict(box=True,mode='None',behind=True), 'bottom-box':dict(box=True,props='anchor="b"'),
    'center-box':dict(box=True,props='anchor="ctr" lIns="0" tIns="0" rIns="0" bIns="0"'),
    'above':ABOVE, 'above-top':dict(ABOVE,mode='TopAndBottom'),
    'negative-square':NEGATIVE, 'negative-overlay':dict(NEGATIVE,mode='None'),
    'page-aligned':dict(horizontal=('page','align','right'),vertical=('page','align','center')),
    'character-line':dict(horizontal=('character','posOffset','127000'),vertical=('line','posOffset','127000')),
    'picture-offset':dict(edits=OFF), 'box-offset':dict(box=True,edits=OFF),
    'picture-inner-size':dict(edits=SMALL), 'box-inner-size':dict(box=True,edits=SMALL),
    'rotated-picture':dict(edits=[('<a:xfrm>','<a:xfrm rot="5400000">')]),
    'rotated-box':dict(box=True,edits=[('<a:xfrm>','<a:xfrm rot="5400000">')]),
    'flipped-picture':dict(edits=[('<a:xfrm>','<a:xfrm flipH="1">')]),
    'cropped-picture':dict(edits=[('<a:stretch>','<a:srcRect l="25000"/><a:stretch>')]),
    'page-before':dict(edits=[('<w:pPr></w:pPr><w:r><w:drawing>',
                               '<w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:drawing>')]),
}
for width in (46.9,47):
    extent = f'cx="{round(width*12700)}" cy="508000"'
    CASES['width-'+str(width)] = dict(box=True,mode='None',props='anchor="t" lIns="0" rIns="0"',
                                      edits=[('cx="1270000" cy="508000"',extent),('BOX-文字','文'*12)])


for name,w,h in [('oversize-page',472,630),('thin-strip',500,900),('continued-paragraph',330,560)]:
    CASES[name] = dict(horizontal=('page','posOffset','0'),vertical=('page','posOffset','0'),
                       edits=[('<wp:extent cx="1270000" cy="508000"',
                               f'<wp:extent cx="{w*12700}" cy="{h*12700}"')])


for name,label in [('latin-word','浮动文本框 INFO'),('mixed-token','浮动文本框 B12A'),
                   ('spaced-number','浮动文本框 1234'),('cjk-number','北京市新街口外大街19号北师大')]:
    CASES[name] = dict(box=True,mode='None',edits=[('BOX-文字',label),('1270000','1016000')])


if __name__ == '__main__':
    import argparse
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('output',type=Path)
    dest = parser.parse_args().output
    dest.mkdir(parents=True,exist_ok=True)
    for name,options in CASES.items():
        make_case(dest/(name+'.docx'),**options)
