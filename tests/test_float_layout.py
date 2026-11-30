from pathlib import Path
import sys
import tempfile
import unittest
import zipfile
from xml.etree import ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT))
from float_cases import CASES, make_case
from flow import render_docx


class FloatingLayoutTest(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.dest = Path(temp.name)

    def source(self,key):
        src = self.dest/(key+'.docx')
        make_case(src,**CASES[key])
        return src

    def portable(self,key):
        return render_docx(self.source(key),self.dest)['pages']

    def test_wrap_and_origin(self):
        page, = self.portable('square')
        glyphs = page['glyphs']
        self.assertAlmostEqual(glyphs[17][1],232.6141732,places=4)
        self.assertAlmostEqual(glyphs[17][2],75.06)
        for key in ['left','right','largest','tight-triangle','through-triangle']:
            self.assertEqual(self.portable(key)[0]['glyphs'],glyphs)
        earlier, = self.portable('above')
        self.assertEqual(earlier['glyphs'][0][1],146)
        page, = self.portable('picture-offset')
        self.assertEqual(page['glyphs'],glyphs)
        img = ET.parse(self.dest/page['image']).find('.//{*}image')
        self.assertAlmostEqual(float(img.get('x')),147.6141732,places=4)
        self.assertAlmostEqual(float(img.get('y')),73.4)

    def test_textbox_width_and_layer(self):
        for key,expected in [('width-46.9',4),('width-47',5)]:
            page, = self.portable(key)
            text = page['glyphs'][-12:]
            self.assertEqual(sum(g[2]==text[0][2] for g in text),expected)
        back, = self.portable('back-box')
        self.assertEqual(''.join(chr(g[0]) for g in back['glyphs'][:6]),'BOX-文字')
        page, = self.portable('rotated-picture')
        group = next(g for g in ET.parse(self.dest/page['image']).iter() if g.find('{*}image') is not None)
        a,b,c,d,tx,ty = map(float,group.get('transform')[7:-1].split())
        self.assertAlmostEqual(b,1)
        self.assertAlmostEqual(c,-1)
        img = group.find('{*}image')
        x,y = float(img.get('x')),float(img.get('y'))
        self.assertAlmostEqual(a*x+c*y+tx,197.6141732,places=4)
        self.assertAlmostEqual(b*x+d*y+ty,33.4,places=4)

    def test_inline_picture_inside_box_is_painted_once(self):
        with zipfile.ZipFile(ROOT/'validation/odd-docx/docx/flag-inline.docx') as package:
            xml = package.read('word/document.xml').decode()
        start = xml.index('<w:drawing>')
        end = xml.index('</w:drawing>',start)+len('</w:drawing>')
        src = self.dest/'box-picture.docx'
        make_case(src,box=True,mode='None',edits=[('<w:t>BOX-文字</w:t>',xml[start:end])])
        page, = render_docx(src,self.dest)['pages']
        images = ET.parse(self.dest/page['image']).findall('.//{*}image')
        self.assertEqual(len(images),1)
        self.assertAlmostEqual(float(images[0].get('x')),134.814173,places=4)
