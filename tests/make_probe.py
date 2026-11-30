"""Generate a non-private DOCX fixture using only the standard library."""
import binascii
import struct
import sys
import zlib
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED

def make(path):
    w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    rel='http://schemas.openxmlformats.org/package/2006/relationships'
    office='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    def para(text,size,extra=''):
        return f'<w:p><w:pPr><w:spacing w:after="0"/>{extra}</w:pPr><w:r><w:rPr><w:sz w:val="{size}"/><w:color w:val="195FAA"/></w:rPr><w:t>{text}</w:t></w:r></w:p>'
    cell=lambda s: '<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>'+para(s,24)+'</w:tc>'
    body=para('分页与字距测试',40,'<w:jc w:val="center"/>')
    for sz in [20,24,32]:
        body+=para('甲乙丙丁 ABC 123',sz)*3
    body+='<w:tbl><w:tblPr><w:tblBorders>'+''.join(f'<w:{k} w:val="single" w:sz="8" w:color="334455"/>' for k in ['top','left','bottom','right','insideH','insideV'])+'</w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>'+cell('左侧单元格')+cell('右侧单元格')+'</w:tr></w:tbl>'
    body+=para('第二页图像',28,'<w:pageBreakBefore/>')
    body+='<w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/><wp:docPr id="1" name="color patch"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="probe.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>'
    body+='<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:left="1440" w:right="1440" w:bottom="1440"/></w:sectPr>'
    def chunk(t,d):
        return struct.pack('>I',len(d))+t+d+struct.pack('>I',binascii.crc32(t+d))
    img=b'\x89PNG\r\n\x1a\n'+chunk(b'IHDR',struct.pack('>2I5B',2,1,8,2,0,0,0))+chunk(b'IDAT',zlib.compress(bytes([0,255,0,0,0,127,255])))+chunk(b'IEND',b'')
    with ZipFile(path,'w',ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml','<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
        z.writestr('_rels/.rels',f'<Relationships xmlns="{rel}"><Relationship Id="rId1" Type="{office}/officeDocument" Target="word/document.xml"/></Relationships>')
        z.writestr('word/_rels/document.xml.rels',f'<Relationships xmlns="{rel}"><Relationship Id="rId1" Type="{office}/image" Target="media/probe.png"/></Relationships>')
        z.writestr('word/media/probe.png',img)
        z.writestr('word/document.xml',f'<w:document xmlns:w="{w}" xmlns:r="{office}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><w:body>{body}</w:body></w:document>')

if __name__=='__main__':
    make(Path(sys.argv[1]))
