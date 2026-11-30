import math
from pathlib import Path
import sys
import tempfile
import unittest
import zipfile
from xml.etree import ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from flow import render_docx

CASES = ROOT / 'validation/odd-docx/docx'


def text(page):
    return ''.join(chr(g[0]) for g in page['glyphs'])


class FlowRegionsTest(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.dest = Path(temp.name)

    def case(self, name, replacements=()):
        src = CASES / (name + '.docx')
        if not replacements:
            return src
        dst = self.dest / (name + '.docx')
        with zipfile.ZipFile(src) as source, zipfile.ZipFile(dst, 'w') as target:
            for filename in source.namelist():
                content = source.read(filename)
                if filename == 'word/document.xml':
                    for old, new in replacements:
                        self.assertIn(old, content)
                        content = content.replace(old, new, 1)
                target.writestr(filename, content)
        return dst

    def test_section_paper(self):
        pages = render_docx(self.case('foldout'), self.dest)['pages']
        self.assertEqual([(p['width'], p['height']) for p in pages], [(295, 430), (550, 325)])
        for p, prefix in zip(pages, ['口袋地图', '全景折页']):
            self.assertTrue(text(p).startswith(prefix))
            svg = ET.parse(self.dest / p['image']).getroot()
            self.assertEqual(list(map(float, svg.get('viewBox').split()[2:])), [p['width'], p['height']])

    def test_column_break_positions(self):
        for count, expected_x, expected_y in [(2, 214, 57.96), (1, 41, 95.76)]:
            src = self.case('columns', [(b'w:num="2"', f'w:num="{count}"'.encode())])
            page, = render_docx(src, self.dest)['pages']
            marker = next(g for g in page['glyphs'] if g[0] == ord('右'))
            self.assertAlmostEqual(marker[1], expected_x)
            self.assertAlmostEqual(marker[2], expected_y)

    def test_table_continuation(self):
        extra_header = [(b'<w:cantSplit/>', b'<w:cantSplit/><w:tblHeader/>')]
        for name, changes, repeating in [('tide-repeat', [], True), ('tide-plain', [], False),
                                         ('tide-repeat', extra_header, False)]:
            pages = render_docx(self.case(name, changes), self.dest)['pages']
            self.assertEqual(len(pages), 3)
            self.assertEqual([text(p).count('TIDE-HEAD') for p in pages],
                             [1, int(repeating), int(repeating)])
            self.assertAlmostEqual(pages[1]['glyphs'][0][2], 53.41 if repeating else 57.91)
            self.assertIn('T-24' if repeating else 'T-25', text(pages[2])[:25])

    def test_rotated_inline_picture(self):
        # The 100 × 40 image starts at (41, 63.4).
        for angle, next_x, next_y, tx in [(30, 147.60254, 144.30096, 61.), (90, 81., 159.65994, 81.),
                                          (180, 141., 99.65994, 141.), (-90, 81., 159.65994, 41.)]:
            src = self.case('flag-rotate', [(b'rot="5400000"', f'rot="{angle*60000}"'.encode())])
            page, = render_docx(src, self.dest)['pages']
            following = text(page).index('  A-17')
            self.assertAlmostEqual(page['glyphs'][following][1], next_x, places=3)
            self.assertAlmostEqual(page['glyphs'][following][2], next_y, places=3)
            image = ET.parse(self.dest/page['image']).find('.//{*}image')
            matrix = list(map(float, image.get('transform')[7:-1].split()))
            self.assertAlmostEqual(matrix[1], math.sin(math.radians(angle)))
            self.assertAlmostEqual(matrix[4], tx)
            self.assertAlmostEqual(matrix[5], 63.4)
