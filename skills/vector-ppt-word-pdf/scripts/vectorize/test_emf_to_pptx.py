"""Synthetic EMF conversion regression tests; no real documents are used."""
import io
import json
import math
import struct
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from lxml import etree
from PIL import Image
import emf_parse
from emf_to_pptx import build_group
import pptx_package as pp

HERE = Path(__file__).resolve().parent
CLI = HERE / 'emf_to_pptx.py'


def record(t, payload=b''):
    return struct.pack('<II', t, 8 + len(payload)) + payload


def synthetic(extra=b''):
    h = bytearray(88)
    struct.pack_into('<II', h, 0, 1, 88)
    struct.pack_into('<4i', h, 8, 0, 0, 100, 100)
    struct.pack_into('<4i', h, 24, 0, 0, 2540, 2540)
    struct.pack_into('<I', h, 40, 0x464d4520)
    struct.pack_into('<2i', h, 72, 100, 100)
    struct.pack_into('<2i', h, 80, 25, 25)
    return bytes(h) + record(27, struct.pack('<2i', 10, 10)) + record(54, struct.pack('<2i', 90, 90)) + record(43, struct.pack('<4i', 20, 20, 60, 60)) + extra + record(14, struct.pack('<III', 0, 0, 20))


def rec(t, fmt, *args):
    return record(t, struct.pack('<' + fmt, *args))


def select(handle):
    return rec(37, 'I', handle)


def only(records):
    return synthetic()[:88] + records + rec(14, 'III', 0, 0, 20)


def group(records):
    # Reference device 4 px/mm; 25.4 mm frame. Exact 1000 EMU per device px.
    pkg = pp.new_deck(101600, 101600)
    part = pkg.slide_parts()[0]
    root, _, report = build_group(pkg, part, pkg.rels(part), only(records),
                                   (0, 0, 101600, 101600), 'fixture', 2)
    return root, pkg, report


def dib(transform, clip=b'', rop=0xcc0020, bits=None):
    # Two different pixels, top-down uncompressed 24-bit DIB, stride 8.
    bits = bytes((0, 0, 255, 255, 0, 0, 0, 0)) if bits is None else bits
    hdr = struct.pack('<IiiHHIIiiII', 40, 2, -1, 1, 24, 0, 8, 0, 0, 0, 0)
    fields = struct.pack('<4i6i6I2i', *(0,)*8, 2, 1, 80, 40, 120, 8, 0, rop, 20, 10)
    return clip + rec(35, '6f', *transform) + record(81, fields + hdr + bits)


def label(face, weight):
    font = bytearray(324)  # EMREXTCREATEFONTINDIRECTW payload
    struct.pack_into('<I5i', font, 0, 1, -12, 0, 0, 0, weight)
    encoded = face.encode('utf-16-le'); font[32:32+len(encoded)] = encoded
    txt = bytearray(72)
    struct.pack_into('<IffiiIII', txt, 16, 2, 1., 1., 8, 16, 1, 76, 0)
    txt[68:70] = 'A'.encode('utf-16-le')
    return record(82, font) + select(1) + rec(22, 'I', 24) + record(84, txt)


def gradient(mode=0):
    return record(118, struct.pack('<4i3I', 0, 0, 80, 90, 2, 1, mode)
                  + struct.pack('<ii4H', 10, 20, 0xff00, 0, 0, 0)
                  + struct.pack('<ii4H', 80, 90, 0, 0, 0xff00, 0)
                  + struct.pack('<II', 0, 1))


class Tests(unittest.TestCase):
    def runcli(self, *args, ok=True):
        result = subprocess.run([sys.executable, '-B', str(CLI), *map(str, args)], capture_output=True, text=True)
        if ok:
            self.assertEqual(result.returncode, 0, result.stderr)
        else:
            self.assertNotEqual(result.returncode, 0, result.stdout)
        return result

    def test_emf_and_picture_conversion(self):
        with tempfile.TemporaryDirectory(dir=HERE) as td:
            d = Path(td); source = d / 'sample.emf'; source.write_bytes(synthetic())
            deck = d / 'out.pptx'; report = d / 'out.json'
            self.runcli(source, deck, '--report', report)
            out = pp.Package(deck); root = etree.fromstring(out.parts[out.slide_parts()[0]])
            self.assertEqual(len(root.xpath('.//p:grpSp', namespaces=pp.NS)), 1)
            self.assertGreater(len(root.xpath('.//p:sp', namespaces=pp.NS)), 0)
            self.assertTrue(json.loads(report.read_text(encoding='utf8'))[0]['stats']['lines'])
            self.runcli(source, deck, ok=False)
            inp = d / 'pic.pptx'; converted = d / 'converted.pptx'
            pkg = pp.new_deck(914400, 914400)
            pp.add_picture(pkg, pkg.slide_parts()[0], source.read_bytes(), (100, 200, 300000, 400000), 'synthetic')
            pkg.save(inp)
            original = inp.read_bytes()
            self.runcli(inp, converted)
            self.assertEqual(inp.read_bytes(), original)
            result = pp.Package(converted); root = etree.fromstring(result.parts[result.slide_parts()[0]])
            self.assertEqual(len(root.xpath('.//p:pic', namespaces=pp.NS)), 0)
            self.assertGreater(len(root.xpath('.//p:grpSp/p:sp', namespaces=pp.NS)), 0)

    def test_fixed_modes_origins_world_transform_and_ignored_extents(self):
        for mode, scale in enumerate((1, .4, .04, 1.016, .1016, 4*25.4/1440), start=1):
            with self.subTest(mode=mode):
                data = (rec(17, 'I', mode) + rec(9, 'ii', 3, 7) + rec(11, 'ii', 500, -900)
                        + rec(10, 'ii', 10, 20) + rec(12, 'ii', 30, 40)
                        + rec(35, '6f', 1, 0, 0, 1, 10, 20) + rec(54, 'ii', 100, 100))
                emf = emf_parse.parse(only(data)); self.assertFalse(emf.warnings)
                start, end = emf.prims[-1]['subs'][0][0]
                self.assertEqual(start, ('M', 30., 40.))
                self.assertAlmostEqual(end[1], 30 + 100*scale)
                self.assertAlmostEqual(end[2], 40 + 100*scale*(1 if mode == 1 else -1))

    def test_variable_modes_and_restore(self):
        r = (rec(17, 'I', 8) + rec(9, 'ii', 10, 10) + rec(11, 'ii', -20, 40)
             + rec(31, '4i', 3, 2, 1, 2) + rec(32, '4i', 2, 1, 1, 1)
             + record(33) + rec(17, 'I', 7) + rec(9, 'ii', 10, 10) + rec(11, 'ii', -50, 20)
             + rec(54, 'ii', 10, 10) + rec(34, 'i', -1) + rec(54, 'ii', 10, 10))
        prims = emf_parse.parse(only(r)).prims
        self.assertEqual([p['subs'][0][0][-1] for p in prims], [('L', -20, 20), ('L', -15, 20)])

    def test_paint_order_and_editable_cells(self):
        r = b''.join(rec(38, 'IIiiI', i, 0, 0, 0, c) for i,c in ((1,255),(2,0xff0000)))
        for i, (x, y) in enumerate(((70, 10), (10, 70), (60, 60))):
            r += select((1,2,1)[i]) + rec(27, 'ii', 50, 50) + rec(54, 'ii', x, y)
        root, _, _ = group(r)
        self.assertEqual(root.xpath('.//a:ln/a:solidFill/a:srgbClr/@val', namespaces=pp.NS),
                         ['FF0000', '0000FF', 'FF0000'])
        r = select(0x80000008); colors = [48, 49, 50, 51, 52, 53, 53]
        for i, c in enumerate(colors):
            r += rec(39, '4I', i+1, 0, c, 0) + select(i+1) + rec(43, '4i', 10*i, 0, 10*i+10, 20)
        root, _, stats = group(r)
        self.assertEqual(stats['stats']['gradients'], 0)
        self.assertEqual(root.xpath('p:sp/p:spPr/a:solidFill/a:srgbClr/@val', namespaces=pp.NS),
                         ['%02X0000' % c for c in colors])

    def test_explicit_gradient_reflected_and_clipped(self):
        r = rec(30, '4i', 30, 20, 65, 90) + rec(35, '6f', -1, 0, 0, 1, 90, 0) + gradient()
        root, _, stats = group(r)
        self.assertEqual(stats['stats']['gradients'], 1)
        self.assertEqual(root.xpath('.//a:gs/a:srgbClr/@val', namespaces=pp.NS), ['4900B6','C80037'])
        self.assertEqual(root.xpath('.//a:lin/@ang', namespaces=pp.NS), ['0'])
        root, _, _ = group(gradient(1))
        self.assertEqual(root.xpath('.//a:lin/@ang', namespaces=pp.NS), ['5400000'])

    def test_rotated_bitmap_corners_crop_and_pixels(self):
        for xform, clipped in (((0,1,-1,0,60,30), False), ((0,1,-1,0,60,30), True),
                               ((.8,.6,.6,-.8,50,50), False)):
            with self.subTest(xform=xform, clipped=clipped):
                root, pkg, _ = group(dib(xform, rec(30, '4i', 50, 35, 60, 50) if clipped else b''))
                xf = root.find('p:pic/p:spPr/a:xfrm', pp.NS)
                off, ext = xf.find('a:off', pp.NS), xf.find('a:ext', pp.NS)
                w,h = [int(ext.get(k)) for k in ('cx','cy')]
                self.assertEqual((w,h), (15000 if clipped else 20000, 10000))
                cx,cy = int(off.get('x'))+w/2, int(off.get('y'))+h/2
                a = math.radians(int(xf.get('rot','0'))/60000)
                for u,v in ((0,0),(1,0),(0,1),(1,1)):
                    dx,dy = (u-.5)*w,(v-.5)*h*(-1 if xf.get('flipV')=='1' else 1)
                    expected = emf_parse.apply(xform, (5+15*u if clipped else 20*u), 10*v)
                    self.assertAlmostEqual(cx+dx*math.cos(a)-dy*math.sin(a), expected[0]*1000, delta=1)
                    self.assertAlmostEqual(cy+dx*math.sin(a)+dy*math.cos(a), expected[1]*1000, delta=1)
                if clipped:
                    self.assertEqual(root.find('.//a:srcRect', pp.NS).get('l'), '25000')
                png, = [v for k,v in pkg.parts.items() if k.endswith('.png')]
                with Image.open(io.BytesIO(png)) as im:
                    self.assertEqual([im.getpixel((i,0))[:3] for i in range(2)], [(255,0,0),(0,0,255)])

    def test_reference_device_extensions(self):
        r = rec(17,'I',2) + rec(54,'ii',100,100)
        original = only(r)
        for description in (False, True):
            with self.subTest(description=description):
                header = bytearray(original[:88] + bytes(20))
                struct.pack_into('<I',header,4,108)
                struct.pack_into('<2i',header,100,20000,50000)
                if description:
                    # 20 bytes of optional description, not a header extension.
                    struct.pack_into('<2I',header,60,10,88)
                e = emf_parse.parse(header + original[88:])
                self.assertEqual(e.prims[0]['subs'][0][0][-1], ('L',40,-40) if description else ('L',50,-20))

    def test_plgblt_and_mask_order(self):
        ident = emf_parse.IDENT
        payload = bytearray(132)
        struct.pack_into('<6i4i6f', payload,16, 60,30,60,50,50,30,0,0,2,1,*ident)
        struct.pack_into('<5I', payload,84, 0,140,40,180,8)
        root, _, _ = group(record(79, payload + dib(ident)[-48:]))
        xf = root.find('.//p:pic/p:spPr/a:xfrm', pp.NS)
        self.assertEqual(xf.get('rot'), '5400000')
        self.assertEqual(xf.find('a:ext',pp.NS).get('cx'), '20000')
        mask = dib(ident, rop=0xee0086, bits=bytes([255]*3+[0]*5))
        src = dib(ident, rop=0x8800c6, bits=bytes([0,0,255]+[255]*3+[0,0]))
        _, pkg, _ = group(mask + src)
        png, = [v for k,v in pkg.parts.items() if k.endswith('.png')]
        with Image.open(io.BytesIO(png)) as im:
            self.assertEqual((im.getpixel((0,0)),im.getpixel((1,0))[3]), ((255,0,0,255),0))
        with self.assertRaisesRegex(ValueError,'interleaved'):
            group(mask + rec(43,'4i',0,0,10,10) + src)
        with self.assertRaisesRegex(ValueError,'incomplete'):
            group(mask)

    def test_named_semibold(self):
        for face, weight, out, bold in [('Graphik Semibold',600,'Graphik Semibold','0'),
                                       ('Graphik',600,'Graphik Semibold','0'),
                                       ('Arial',700,'Arial','1')]:
            root, _, _ = group(label(face,weight))
            r = root.find('.//a:rPr', pp.NS)
            self.assertEqual((r.find('a:latin', pp.NS).get('typeface'), r.get('b')), (out,bold))

    def test_reject_before_output_even_with_warning_override(self):
        cases = [(rec(17, 'I', 99), 'mapping mode'), (gradient(2), 'gradient mesh mode'),
                 (dib((1,0,.5,1,0,0)), 'sheared bitmap'),
                 (dib((.8,.6,-.6,.8,30,30), rec(30,'4i',0,0,42,100)), 'bitmap clip'),
                 (label('Arial',600), 'font weight')]
        with tempfile.TemporaryDirectory(dir=HERE) as td:
            src, dst = Path(td)/'bad.emf', Path(td)/'out.pptx'
            for records, error in cases:
                with self.subTest(error=error):
                    src.write_bytes(only(records))
                    result = self.runcli(src, dst, '--allow-warnings', ok=False)
                    self.assertIn(error, result.stderr)
                    self.assertFalse(dst.exists())

    def test_unknown_and_truncated(self):
        with tempfile.TemporaryDirectory(dir=HERE) as td:
            d = Path(td); source = d / 'unknown.emf'; source.write_bytes(synthetic(record(999)))
            output = d / 'out.pptx'
            r = self.runcli(source, output, ok=False)
            self.assertIn('unsupported_record_999', r.stderr)
            self.assertFalse(output.exists())
            self.assertIn('unsupported_record_999', self.runcli(source, output, '--allow-warnings', ok=False).stderr)
            self.assertFalse(output.exists())
            bad = d / 'bad.emf'; bad.write_bytes(synthetic()[:-10])
            self.runcli(bad, d / 'bad.pptx', ok=False)


if __name__ == '__main__':
    unittest.main()
