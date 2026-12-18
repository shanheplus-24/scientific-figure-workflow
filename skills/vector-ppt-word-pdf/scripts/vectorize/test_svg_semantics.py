"""In-memory SVG parser/strict-boundary regressions. No Office or external files."""
import base64
import io
import unittest

from PIL import Image
from pptx_package import new_deck
from svg_parse import parse
from svg_to_pptx import append_svg


def svg(body, attrs=''):
    return ('<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" '
            'viewBox="0 0 100 100" ' + attrs + '>' + body + '</svg>').encode()


RECT = '<rect width="10" height="10"/>'
STOPS = '<stop stop-color="red"/><stop offset=".5" stop-color="blue"/><stop offset=".5" stop-color="#00ff00"/><stop offset="1" stop-color="white"/>'


class Semantics(unittest.TestCase):
    def test_use_symbol_viewbox_meet_and_inheritance(self):
        data = svg('<defs><symbol id="s" viewBox="5 5 10 10"><circle cx="10" cy="10" r="2"/></symbol></defs>'
                   '<use href="#s" width="40" height="20" x="3" y="7" fill="red"/>'
                   '<use xlink:href="#s" width="20" height="20" fill="blue"/>')
        doc = parse(data)
        self.assertFalse(doc.warnings)
        self.assertEqual([p['subs'][0][0][0] for p in doc.prims], [('M', 27,17), ('M',14,10)])
        self.assertEqual([p['ellipse_bbox'] for p in doc.prims], [(19,13,27,21), (6,6,14,14)])
        self.assertEqual([p['fill']['color'] for p in doc.prims], [(255,0,0), (0,0,255)])

    def test_symbol_viewport_no_viewbox_and_slice(self):
        for spec in ('', ' viewBox="0 0 10 20" preserveAspectRatio="xMinYMin slice"'):
            data = svg('<symbol id="s"'+spec+'><rect x="20" width="1" height="2"/></symbol>'
                       '<use href="#s" width="10" height="10"/>'+RECT)
            self.assertEqual(len(parse(data).prims), 1)

    def test_empty_clip_is_not_absent_clip(self):
        data = svg('<defs><clipPath id="e"/><clipPath id="d"><rect width="0" height="4"/></clipPath></defs>'
                   '<style>.off{clip-path:url(#e)}</style><g class="off">'+RECT+'</g>'
                   '<g clip-path="url(#d)">'+RECT+'</g>'+RECT)
        self.assertEqual(len(parse(data).prims), 1)
        self.assertFalse(parse(svg('<clipPath id="e"/>'+RECT, 'clip-path="url(#e)"')).prims)

    def test_css_wildcard_class_order_display_and_visibility(self):
        data = svg('<style>/* class > universal > presentation */.off{display:none}.b{fill:red}.a{fill:blue}'
                   '*{fill:green;stroke-linejoin:round;stroke-linecap:butt}</style>'
                   '<g class="off"><rect width="1" height="1" style="display:inline"/></g>'
                   '<g visibility="hidden">'+RECT+'<rect class="a b" visibility="visible" width="1" height="1"/></g>'
                   '<rect fill="red" width="1" height="1"/><rect class="a" style="fill:white" width="1" height="1"/>')
        d = parse(data)
        self.assertEqual([p['fill']['color'] for p in d.prims], [(0,0,255),(0,128,0),(255,255,255)])
        self.assertEqual(d.warnings, {})

    def test_opacity_css_precedence_and_subthreshold_alpha(self):
        data = svg('<style>.f{opacity:.2}.tiny{opacity:0.0005}</style><g fill-opacity="20%">'
                   '<rect class="f" opacity="0.1" style="opacity: 50%" width="1" height="2"/>'
                   '<rect class="tiny" width="1" height="2"/></g>'
                   '<line stroke="red" x2="4" opacity="60%" stroke-opacity="50%"/>')
        p = parse(data).prims
        self.assertAlmostEqual(p[0]['fill']['alpha'], .1)
        self.assertAlmostEqual(p[1]['fill']['alpha'], .0001)
        self.assertAlmostEqual(p[2]['stroke']['alpha'], .3)

    def test_gradient_stop_contract_bounding_box_and_css(self):
        d = parse(svg('<defs><style>.b{stop-color:currentColor;stop-opacity:25%}</style><g color="blue">'
                      '<linearGradient id="g" x1="25%" x2="75%"><stop stop-color="#f00"/>'
                      '<stop offset="100%" class="b"/></linearGradient></g></defs>'
                      '<rect x="10" y="4" width="20" height="5" transform="translate(3 2) scale(2)" fill-opacity=".8" opacity=".5" fill="url(#g)"/>'))
        self.assertEqual(d.warnings, {})
        f = d.prims[0]['fill']
        self.assertEqual(f['grad_axis'], 'x')
        self.assertEqual(f['grad_abs'], [(33.,(255,0,0),.4),(53.,(0,0,255),.1)])

    def test_gradient_reference_reverse_hard_edge_and_stroke(self):
        d = parse(svg('<defs><linearGradient id="base">'+STOPS+'</linearGradient>'
                      '<linearGradient id="g" href="#base" x1="0" y1="10" x2="0" y2="0" '
                      'gradientUnits="userSpaceOnUse" gradientTransform="translate(2 5)"/></defs>'
                      '<rect width="8" height="20" fill="url(#g)" stroke="black"/>'))
        p = d.prims[0]
        self.assertEqual(p['stroke']['color'], (0,0,0))
        self.assertEqual(p['fill']['grad_axis'], 'y')
        self.assertEqual(p['fill']['grad_abs'], [(5.,(255,255,255),1.),(10.,(0,255,0),1.),(10.,(0,0,255),1.),(15.,(255,0,0),1.)])

    def test_zero_and_single_stop_and_degenerate(self):
        for stops, grad_attrs, expected in [('', '', None), ('<stop stop-color="red"/>', '', (255,0,0)), (STOPS, 'x2="0"', (255,255,255))]:
            d = parse(svg('<linearGradient id="g" '+grad_attrs+'>'+stops+'</linearGradient><rect width="2" height="2" fill="url(#g)"/>'))
            self.assertEqual(d.prims[0]['fill']['color'] if d.prims else None, expected)

    def test_partial_clip_is_painted_area_not_centerline(self):
        from shapely.geometry import Polygon
        doc = parse(svg('<clipPath id="c"><rect width="6" height="10"/></clipPath>'
                        '<path clip-path="url(#c)" d="M-4 5L7 5" fill="none" stroke="red" '
                        'stroke-opacity=".4" stroke-width="2" stroke-linecap="square"/>'))
        p, = doc.prims
        self.assertTrue(p['outlined_clip'])
        self.assertEqual(p['source_stroke']['width'], 2)
        self.assertEqual(p['fill'], {'color': (255,0,0), 'alpha': .4})
        poly = Polygon([c[1:] for c in p['subs'][0][0]])
        self.assertEqual(poly.bounds, (0,4,6,6))
        self.assertEqual(poly.area, 12)
        # With a round join at (3,5) wholly within the viewport, even a slight
        # flattening would be incorrect: use neither the centreline nor a bevel.
        with self.assertRaisesRegex(ValueError, 'round join'):
            parse(svg('<clipPath id="c"><rect width="6" height="10"/></clipPath>'
                      '<path clip-path="url(#c)" d="M-1 8L3 5L8 8" fill="none" stroke="red" stroke-linejoin="round"/>'))

    def test_image_alpha_is_separate_from_pixel_alpha(self):
        buf = io.BytesIO()
        Image.new('RGBA', (1,1), (1,2,3,100)).save(buf, format='PNG')
        data = svg('<image style="opacity:.4" href="data:image/png;base64,'+base64.b64encode(buf.getvalue()).decode()+'"/>')
        p, = parse(data).prims
        self.assertEqual(p['rgba'].getpixel((0,0)), (1,2,3,100))
        self.assertEqual(p['alpha'], .4)

    def test_unsupported_fails_before_package_mutation_in_both_modes(self):
        cases = ['<g opacity=".5">'+RECT+RECT+'</g>', '<rect style="opacity:.3;fill:red;stroke:blue" width="2" height="2"/>',
                 '<use href="#missing"/>', '<symbol id="s"><use href="#s"/></symbol><use href="#s"/>',
                 '<g clip-path="url(#missing)">'+RECT+'</g>', '<clipPath id="c"><text>T</text></clipPath><g clip-path="url(#c)">'+RECT+'</g>',
                 '<style>g path{display:none}</style>'+RECT, '<style>.q{mask:url(#m)}</style><g class="q">'+RECT+'</g>',
                 '<rect width="2" height="3" fill="url(#absent)"/>', '<path d="M0 0L1 1" stroke="url(#s)"/>',
                 '<g filter="url(#f)">'+RECT+'</g>', '<switch>'+RECT+'</switch>', '<rect width="20%" height="1"/>',
                 '<linearGradient id="g" x2="1" y2="1">'+STOPS+'</linearGradient><rect fill="url(#g)" width="2" height="2"/>',
                 '<linearGradient id="g" gradientTransform="skewX(30)">'+STOPS+'</linearGradient><rect fill="url(#g)" width="2" height="2"/>',
                 '<radialGradient id="g"/><rect fill="url(#g)" width="2" height="2"/>']
        for body in cases:
            for opt_in in (True, False):
                with self.subTest(body=body, allow_approximate=opt_in):
                    pkg = new_deck(100000,100000,1)
                    before = dict(pkg.parts)
                    with self.assertRaises(ValueError):
                        append_svg(pkg, pkg.slide_parts()[0], svg(body), (0,0,100000,100000), allow_approximate=opt_in)
                    self.assertEqual(pkg.parts, before)


if __name__ == '__main__':
    unittest.main()
