"""Offline PowerPoint export planning/publishing tests. No COM object is ever created."""
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

from pptx_package import new_deck
import render_pptx as rp


class RenderSafetyTests(unittest.TestCase):
    def setUp(self):
        temp=tempfile.TemporaryDirectory(dir=Path(__file__).resolve().parent)
        self.addCleanup(temp.cleanup)
        self.root=Path(temp.name); self.deck=self.root/'source.pptx'; self.out=self.root/'out'
        new_deck(6480000,1800000,2).save(self.deck); self.original=self.deck.read_bytes()
        self.assertNotIn('comtypes',rp.__dict__)

    def tearDown(self):
        self.assertEqual(self.deck.read_bytes(),self.original)

    def test_reject_before_com_or_output_creation(self):
        cases=[dict(name=s) for s in ('../x{n}.png','..\\x{n}.png',str(self.root/'escape.png'),
                'C:drive.png','NUL.png','alt:stream.png','x.png.','{n.__class__}.png','{n:0999999999d}.png','duplicate.png')]
        cases += [dict(slides=s) for s in ([],[0],[3],[1,1])]+[dict(width=0),dict(pdf=self.deck),dict(name='source.pptx')]
        with patch.object(rp,'_render_stage') as backend:
            for kw in cases:
                with self.subTest(kw=kw),self.assertRaises((ValueError,FileExistsError)):
                    rp.render(self.deck,self.out,**kw)
            backend.assert_not_called()
        self.assertFalse(self.out.exists()); self.assertEqual(list(self.root.iterdir()),[self.deck])

    def test_existing_png_or_pdf_is_not_overwritten(self):
        self.out.mkdir(); pdf=self.root/'old.pdf'
        for path in [self.out/'s02.png',pdf]:
            path.write_bytes(b'ORIGINAL')
            with patch.object(rp,'_render_stage') as backend,self.assertRaises(FileExistsError):
                rp.render(self.deck,self.out,pdf=pdf)
            backend.assert_not_called(); self.assertEqual(path.read_bytes(),b'ORIGINAL');path.unlink()
        self.assertEqual(list(self.out.iterdir()),[])

    def fake(self,copy,want,staged,dpi,width,retry_s,count):
        self.assertNotEqual(copy,self.deck); self.assertEqual(copy.read_bytes(),self.original)
        self.assertEqual((want,count),([1,2],2))
        for i,p in enumerate(staged):
            self.assertTrue(p.parent.name.startswith('ppt_render_')); self.assertFalse(p.exists()); p.write_bytes(bytes([i+1]))
        for dest in [self.out/'s01.png',self.out/'s02.png',self.root/'whole.pdf']:
            self.assertFalse(dest.exists())

    def test_publish_only_after_all_exports_complete(self):
        pdf=self.root/'whole.pdf'
        with patch.object(rp,'_render_stage',self.fake):
            paths=rp.render(self.deck,self.out,pdf=pdf)
        self.assertEqual([p.read_bytes() for p in [*paths,pdf]],[b'\x01',b'\x02',b'\x03'])
        self.assertTrue(all(not p.is_dir() for p in self.out.iterdir()));self.assertFalse(list(self.root.glob('ppt_render_*')))

    def test_export_failure_cleanup_no_partial_deck(self):
        def fail(*args):
            self.fake(*args); raise RuntimeError('fake PDF export failed')
        with patch.object(rp,'_render_stage',fail),self.assertRaisesRegex(RuntimeError,'fake PDF'):
            rp.render(self.deck,self.out,pdf=self.root/'whole.pdf')
        self.assertFalse(list(self.out.iterdir()));self.assertFalse((self.root/'whole.pdf').exists())
        self.assertFalse(list(self.root.glob('ppt_render_*')))

    def test_racing_output_survives_rollback(self):
        def race(*args):
            self.fake(*args);(self.out/'s02.png').write_bytes(b'created concurrently')
        with patch.object(rp,'_render_stage',race),self.assertRaises(FileExistsError):
            rp.render(self.deck,self.out,pdf=self.root/'whole.pdf')
        self.assertEqual(list(self.out.iterdir()),[self.out/'s02.png'])
        self.assertEqual((self.out/'s02.png').read_bytes(),b'created concurrently');self.assertFalse((self.root/'whole.pdf').exists())

if __name__=='__main__': unittest.main()
