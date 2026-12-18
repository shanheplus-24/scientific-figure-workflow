"""Synthetic, in-memory regression tests; never reads an existing presentation."""
import base64
import io
import os
import tempfile
from pathlib import Path
import unittest
from lxml import etree
from PIL import Image
import svg_parse
from pptx_package import new_deck, NS
from svg_to_pptx import append_svg


class SVGConversionTests(unittest.TestCase):
    def deck(self):
        p = new_deck(3600000, 1800000, 1)
        return p, p.slide_parts()[0]

    def test_native_geometry_and_transforms(self):
        p, slide = self.deck()
        data = b'''<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 200 100">
          <g transform="translate(10 5) scale(2)" fill="#123456">
          <rect x="0" y="0" width="10" height="5"/>
          <path d="M 0 20 C 1 2 3 4 5 6" fill="none" stroke="#ff0000"/></g></svg>'''
        result = append_svg(p, slide, data, (0, 0, 3600000, 1800000))
        root = etree.fromstring(p.parts[slide])
        shapes = root.xpath('.//p:sp', namespaces=NS)
        self.assertEqual(result['shapes'], 2)
        self.assertEqual(len(shapes), 2)
        self.assertEqual(shapes[0].xpath('string(.//a:off/@x)', namespaces=NS), '180000')
        self.assertEqual(shapes[0].xpath('string(.//a:off/@y)', namespaces=NS), '90000')
        self.assertTrue(shapes[1].xpath('.//a:cubicBezTo', namespaces=NS))
        self.assertFalse(root.xpath('.//*[@noGrp="1" or @noGrp="true"]'))

    def test_sibling_clip_does_not_leak(self):
        data = b'''<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100"><defs>
          <clipPath id="c"><rect x="0" y="0" width="10" height="10"/></clipPath></defs>
          <rect x="0" y="0" width="20" height="20" clip-path="url(#c)"/>
          <rect x="50" y="50" width="20" height="20"/></svg>'''
        doc = svg_parse.parse(data)
        self.assertIsNotNone(doc.prims[0]['clip'])
        self.assertIsNone(doc.prims[1]['clip'])
        p, slide = self.deck()
        result = append_svg(p, slide, data, (0, 0, 1800000, 1800000))
        self.assertEqual(result['shapes'], 2)

    def test_unsupported_rejects_without_mutation(self):
        p, slide = self.deck()
        original = dict(p.parts)
        data = b'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 10 10"><text x="1" y="2">X</text></svg>'
        for opt_in in (False, True):
            with self.assertRaisesRegex(ValueError, 'font family'):
                append_svg(p, slide, data, (0, 0, 1000000, 1000000), allow_approximate=opt_in)
            self.assertEqual(p.parts, original)

    def test_embedded_raster_relationship(self):
        buf = io.BytesIO()
        Image.new('RGB', (2, 2), 'red').save(buf, 'PNG')
        img = base64.b64encode(buf.getvalue()).decode('ascii')
        svg = ('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 10 10">'
               '<image x="0" y="0" width="10" height="10" href="data:image/png;base64,' + img + '"/></svg>').encode()
        p, slide = self.deck()
        result = append_svg(p, slide, svg, (0, 0, 1000000, 1000000))
        self.assertEqual(result['stats']['pics'], 1)
        root = etree.fromstring(p.parts[slide])
        rid = root.xpath('string(.//a:blip/@r:embed)', namespaces=NS)
        self.assertIn(rid, p.rel_map(slide))
        self.assertIn(p.rel_map(slide)[rid][1], p.parts)
        output = io.BytesIO()
        p.save(output)
        self.assertGreater(len(output.getvalue()), 1000)

    def test_open_fill_and_stroke_and_reflected_controls(self):
        data = b'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 20 20"><path d="M0 0 Q 5 5 10 10 S 12 12 15 15" fill="blue" stroke="red"/></svg>'
        doc = svg_parse.parse(data)
        self.assertEqual(len(doc.prims), 2)
        self.assertTrue(doc.prims[0]['subs'][0][1])
        self.assertFalse(doc.prims[1]['subs'][0][1])
        self.assertEqual(doc.prims[1]['subs'][0][0][-1][1:3], (10, 10))

    def test_cycle_is_rejected(self):
        data = b'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 10 10"><defs><g id="x"><use href="#x"/></g></defs><use href="#x"/></svg>'
        with self.assertRaisesRegex(ValueError, 'cyclic'):
            svg_parse.parse(data)

    @unittest.skipUnless(os.environ.get('SVG_TEST_POWERPOINT') == '1', 'PowerPoint integration test is opt-in')
    def test_powerpoint_opens_and_renders_synthetic_deck(self):
        import comtypes
        import comtypes.client
        p, slide = self.deck()
        svg = b'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 200 100"><rect x="20" y="20" width="80" height="60" fill="#ff0000"/></svg>'
        append_svg(p, slide, svg, (0, 0, 3600000, 1800000))
        with tempfile.TemporaryDirectory(prefix='svg_test_', dir=Path(__file__).parent) as directory:
            deck = Path(directory) / 'synthetic.pptx'
            image = Path(directory) / 'synthetic.png'
            p.save(deck)
            comtypes.CoInitialize()
            app = comtypes.client.CreateObject('PowerPoint.Application')
            pres = None
            try:
                pres = app.Presentations.Open(str(deck), True, False, False)
                self.assertEqual(pres.Slides.Count, 1)
                pres.Slides.Item(1).Export(str(image), 'PNG', 800, 400)
                with Image.open(image) as im:
                    r, g, b = im.convert('RGB').getpixel((240, 200))
                    self.assertGreater(r, 200)
                    self.assertLess(g, 80)
                    self.assertLess(b, 80)
            finally:
                if pres is not None:
                    pres.Close()
                del pres, app
                comtypes.CoUninitialize()

    def test_paint_server_warned(self):
        data = b'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 10 10"><rect width="2" height="2" fill="url(#g)"/></svg>'
        p, slide = self.deck()
        with self.assertRaisesRegex(ValueError, 'paint_server_unsupported'):
            append_svg(p, slide, data, (0, 0, 100, 100))


if __name__ == '__main__':
    unittest.main()
