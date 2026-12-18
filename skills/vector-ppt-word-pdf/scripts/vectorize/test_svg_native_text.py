"""Synthetic tests only; installed fonts are read, no Office or output files."""
import unittest
from lxml import etree
from PIL import ImageFont
from pptx_package import new_deck, NS
from svg_to_pptx import append_svg
from fontinfo import face

SVG = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100">%s</svg>'
BOX = (0, 0, 1270000, 1270000)  # 1 SVG user unit = 1 pt on the slide


class NativeTextTests(unittest.TestCase):
    def build(self, body, approx=False, box=BOX):
        pkg = new_deck(BOX[2], BOX[3], 1)
        slide = pkg.slide_parts()[0]
        orig = dict(pkg.parts)
        try:
            report = append_svg(pkg, slide, (SVG % body).encode(), box, allow_approximate=approx)
        except ValueError:
            self.assertEqual(pkg.parts, orig, 'failed conversion modified the slide package')
            raise
        self.assertFalse(report['warnings'])
        return etree.fromstring(pkg.parts[slide]).xpath('.//p:sp[p:txBody]', namespaces=NS)

    def test_face_metrics_and_three_anchors(self):
        family = face('Graphik')
        f = ImageFont.truetype(family.path, 2048, index=family.index)
        widths = []
        for s, anchor, factor in [('iiii', 'start', 0), ('WWWW', 'middle', .5), ('MgCl', 'end', 1)]:
            shape, = self.build(f'<text x="40" y="30" font-family="Graphik" font-size="7" text-anchor="{anchor}">{s}</text>')
            xfrm = shape.find('p:spPr/a:xfrm', NS)
            w = int(xfrm.find('a:ext', NS).get('cx'))
            x, y = (int(xfrm.find('a:off', NS).get(k)) for k in ('x', 'y'))
            self.assertAlmostEqual(w, f.getlength(s) * 7 * 12700 / 2048, delta=1)
            self.assertAlmostEqual(x + factor * w, 40 * 12700, delta=1)
            self.assertAlmostEqual(y + family.ppt_baseline_em() * 7 * 12700, 30 * 12700, delta=1)
            widths.append(w)
        self.assertGreater(widths[1], 3 * widths[0])

    def test_nature_style_shape_count_and_rotation(self):
        # Mirrors the upstream syntax; intentionally not a run of house_layout.
        style = "font-size: 7px; font-family: 'Graphik'; text-anchor: middle"
        labels = ''.join(f'<text x="{10+i}" y="20" style="{style}">{i}</text>' for i in range(12))
        shapes = self.build(f'<defs><style>*{{stroke-linejoin:round;stroke-linecap:butt}}</style></defs>' + labels +
                            f'<text x="10" y="20" transform="rotate(-90 10 20)" style="{style}">Axis</text>')
        self.assertEqual(len(shapes), 13)
        self.assertEqual(shapes[-1].find('p:spPr/a:xfrm', NS).get('rot'), str(270 * 60000))
        self.assertTrue(all(s.find('.//a:rPr', NS).get('sz') == '700' for s in shapes))

    def test_native_scripts_and_tail(self):
        shape, = self.build('<text x="2" y="15" font-family="Graphik" font-size="7">MgCl'
                            '<tspan baseline-shift="sub" font-size="70%">2</tspan> (g g'
                            '<tspan style="baseline-shift:super;font-size:.7em">-1</tspan>)</text>')
        runs = shape.findall('.//a:r', NS)
        self.assertEqual([r.find('a:t', NS).text for r in runs], ['MgCl', '2', ' (g g', '-1', ')'])
        self.assertEqual([r.find('a:rPr', NS).get('baseline') for r in runs], [None, '-25000', None, '30000', None])
        self.assertEqual({r.find('a:rPr', NS).get('sz') for r in runs}, {'700'})

    def test_semibold_math_fallback_and_italic(self):
        shape, = self.build('<g font-family="Graphik" font-size="7"><text>a'
                            '<tspan style="font-weight:600">b</tspan>'
                            '<tspan font-family="Graphik Semibold" font-weight="600" font-style="italic">c</tspan>'
                            '<tspan font-family="Latin Modern Math">∥</tspan></text></g>')
        runs = shape.findall('.//a:rPr', NS)
        self.assertEqual([r.find('a:latin', NS).get('typeface') for r in runs],
                         ['Graphik', 'Graphik Semibold', 'Graphik Semibold', 'Latin Modern Math'])
        self.assertEqual({r.get('b') for r in runs}, {'0'})
        self.assertEqual(runs[2].get('i'), '1')

    def test_mathtext_positioned_style_groups(self):
        # Increasing x within each face, exponent emitted after the larger glyphs.
        w = face('Graphik').advance('m') * 7
        sw = face('Graphik').advance('2') * 4.9
        body = (f'<text font-family="Graphik" font-size="7"><tspan x="1" y="5">m</tspan>\n'
                f'  <tspan x="{1+w+sw}" y="5">)</tspan>\n'
                f'  <tspan x="{1+w}" y="2.5" font-size="4.9">2</tspan></text>')
        shape, = self.build(body)
        runs = shape.findall('.//a:r', NS)
        self.assertEqual([r.find('a:t', NS).text for r in runs], ['m', '2', ')'])
        self.assertEqual(runs[1].find('a:rPr', NS).get('baseline'), str(round(100000*2.5/7)))
        self.assertEqual(runs[1].find('a:rPr', NS).get('sz'), '700')

    def test_cli_refusal_never_creates_output(self):
        from contextlib import redirect_stderr
        from io import StringIO
        from pathlib import Path
        import sys
        import tempfile
        from unittest.mock import patch
        from svg_to_pptx import main
        with tempfile.TemporaryDirectory(dir=Path(__file__).resolve().parent) as directory:
            src, dst = (Path(directory) / s for s in ('bad.svg', 'bad.pptx'))
            src.write_bytes((SVG % '<text font-family="Graphik" dx="3">x</text>').encode())
            for flag in ([], ['--allow-approximate']):
                with patch.object(sys, 'argv', ['svg_to_pptx', str(src), str(dst), *flag]), redirect_stderr(StringIO()):
                    with self.assertRaises((SystemExit, ValueError)):
                        main()
                self.assertFalse(dst.exists())

    def test_rejects_in_both_modes_without_package_changes(self):
        cases = [('<text font-family="MadeUpFaceNotInstalled">x</text>', 'font not installed'),
                 ('<text font-family="Graphik">∥</text>', 'lacks U\\+2225'),
                 ('<text font-family="Graphik" dx="4">a</text>', 'attribute dx'),
                 ('<text font-family="Graphik" transform="scale(1 2)">x</text>', 'transform'),
                 ('<text font-family="Graphik"><textPath>x</textPath></text>', 'textPath'),
                 ('<text font-family="Graphik">x²</text>', 'Unicode script'),
                 ('<text font-family="Graphik" font-weight="bold">a</text>', 'Graphik Bold'),
                 ('<text font-family="Graphik"><tspan baseline-shift="super" font-size="25%">x</tspan></text>', 'script size'),
                 ('<text font-family="Graphik" letter-spacing="4">a</text>', 'letter-spacing'),
                 ('<text font-family="Graphik"><tspan x="0" y="5">a</tspan><tspan x="80" y="5">b</tspan></text>', 'gap/overlap'),
                 ('<text font-family="Graphik"><tspan x="0" y="5">a</tspan><tspan x="5" y="20">b</tspan></text>', 'single-line'),
                 ('<text font-family="Graphik" font-weight="900">a</text>', 'font-weight'),
                 ('<defs><clipPath id="cut"><rect width="6" height="12"/></clipPath></defs>'
                  '<text font-family="Graphik" clip-path="url(#cut)">cut</text>', 'clip')]
        for body, reason in cases:
            for approx in (False, True):
                with self.subTest(body=body, approx=approx), self.assertRaisesRegex(ValueError, reason):
                    self.build(body, approx)


if __name__ == '__main__':
    unittest.main()
