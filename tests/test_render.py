import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from xml.etree import ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT))
from make_probe import make

class RenderTest(unittest.TestCase):
    def setUp(self):
        temp=tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.temp=Path(temp.name)
        self.doc=self.temp/'带 空格.docx'
        make(self.doc)

    def run_cli(self,mode,source,out,*extra):
        dest=self.temp/out
        subprocess.run([sys.executable,str(ROOT/'render.py'),mode,str(source),str(dest),*extra],check=True,capture_output=True)
        self.assertTrue((dest/'index.html').is_file())
        return json.loads((dest/'layout.json').read_bytes())['pages']

    def test_portable(self):
        pages=self.run_cli('flow',self.doc,'portable')
        self.assertEqual(len(pages),2)
        self.assertAlmostEqual(pages[0]['width'],595.3)
        coordinates=[(g[1],round(g[2],2)) for g in pages[0]['glyphs'] if g[0]==ord('甲')]
        self.assertEqual(coordinates,[(72,y) for y in (110.6,124.6,138.6,154.72,171.52,188.32,209.36,231.76,254.16)])
        svg=ET.parse(self.temp/'portable/page-2.svg')
        self.assertTrue(svg.find('.//{*}image').get('href').startswith('data:image/png;base64,'))
        self.assertEqual([chr(g[0]) for g in pages[1]['glyphs']],list('第二页图像'))
