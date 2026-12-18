"""Synthetic CFF conversion, identifier-only renaming and no-overwrite contracts."""
from pathlib import Path
import tempfile
import unittest
from fontTools.fontBuilder import FontBuilder
from fontTools.pens.t2CharStringPen import T2CharStringPen
from fontTools.ttLib import TTFont
from otf_to_ttf import main


def make_font(path):
    fb = FontBuilder(1000, isTTF=False); order = ['.notdef','A','alpha']
    fb.setupGlyphOrder(order); fb.setupCharacterMap({65:'A',945:'alpha'})
    fb.setupHorizontalMetrics({n:(550, 0) for n in order}); fb.setupHorizontalHeader(ascent=800, descent=-200)
    fb.setupNameTable(dict(familyName='House Test',styleName='Regular',psName='HouseTest-Regular',fullName='House Test Regular',copyright='Copyright House Test fixture',licenseDescription='House Test fixture terms'))
    fb.setupOS2(sTypoAscender=800,sTypoDescender=-200,usWinAscent=800,usWinDescent=200,fsType=4)
    glyphs={}
    for n in order:
        pen=T2CharStringPen(550,None)
        if n!='.notdef':
            pen.moveTo((0,0)); pen.lineTo((400,0)); pen.lineTo((200,600)); pen.closePath()
        glyphs[n]=pen.getCharString()
    fb.setupCFF('HouseTest-Regular',{'FullName':'House Test Regular','FamilyName':'House Test','Weight':'Regular'},glyphs,{})
    fb.setupPost(); fb.save(path)


class Tests(unittest.TestCase):
    def test_rename_and_legal_metadata(self):
        with tempfile.TemporaryDirectory() as td:
            d=Path(td); src=d/'fixture.otf'; make_font(src); original=src.read_bytes()
            main(d/'out','House Test','Separate Test',src)
            with TTFont(d/'out/fixture.ttf') as f:
                self.assertIn('glyf',f); self.assertEqual(f['name'].getDebugName(1),'Separate Test'); self.assertEqual(f['name'].getDebugName(6),'SeparateTest-Regular'); self.assertEqual(f['name'].getDebugName(0),'Copyright House Test fixture'); self.assertEqual(f['name'].getDebugName(13),'House Test fixture terms'); self.assertEqual(f['OS/2'].fsType,4); self.assertEqual(f.getBestCmap()[945],'alpha')
            self.assertEqual(src.read_bytes(),original)
    def test_refuse_preexisting_and_colliding_filenames(self):
        with tempfile.TemporaryDirectory() as td:
            d=Path(td); src=d/'fixture.otf'; make_font(src); sentinel=d/'fixture.ttf'; sentinel.write_bytes(b'keep')
            with self.assertRaises(FileExistsError): main(d,'House Test','-',src)
            self.assertEqual(sentinel.read_bytes(),b'keep')
            with self.assertRaises(ValueError): main(d/'other','House Test','-',src,src)
            self.assertFalse((d/'other/fixture.ttf').exists())
    def test_refuse_wrong_family(self):
        with tempfile.TemporaryDirectory() as td:
            d=Path(td); src=d/'fixture.otf'; make_font(src)
            with self.assertRaises(ValueError): main(d,'Nonexistent Family','Separate Test',src)
            self.assertFalse((d/'fixture.ttf').exists())

if __name__=='__main__': unittest.main()
