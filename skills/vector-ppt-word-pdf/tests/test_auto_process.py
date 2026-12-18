"""Offline tests for file dispatch, pixel reconstruction, multisection formatting and fonts."""
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.shared import Inches
from PIL import Image,ImageDraw
from pptx import Presentation
from pptx.util import Pt

S=Path(__file__).resolve().parents[1]/'scripts'
sys.path.insert(0,str(S))
from auto_process import route
from png_rebuild import convert
from auto_word import auto_word,Docx,q
from upres_pdf_photos import docx_photos


class Workflow(unittest.TestCase):
    def setUp(self):
        t=tempfile.TemporaryDirectory()
        self.addCleanup(t.cleanup)
        self.root=Path(t.name)
        self.png=self.root/'chart.png'
        self.ppt=self.root/'chart.pptx'
        self.src=self.root/'input.docx'
        self.dst=self.root/'formatted.docx'
        im=Image.new('RGB',(400,300),'white')
        d=ImageDraw.Draw(im)
        d.line([(35,40),(35,250),(370,250)],fill='black',width=3)
        d.rectangle([55,120,105,245],fill='#1D72B2')
        d.rectangle([135,90,185,245],fill='#C56E6F')
        d.ellipse((250,60,265,75),fill='#1D72B2')
        d.line([(210,180),(265,110),(325,175)],fill='#25819D',width=5)
        d.text((60,12),'Label',fill='black')
        im.save(self.png)

    def sample(self):
        d=Document()
        d.add_heading('Test manuscript',0)
        d.add_paragraph('Introduction')
        p=d.add_paragraph('Text ')
        p.add_run('italic').italic=True
        p.add_run('2').font.superscript=True
        d.add_heading('Details',3)
        d.add_picture(str(self.png),width=Inches(2))
        d.add_paragraph('Figure 1. Example')
        sec=d.add_section()
        sec.orientation=WD_ORIENT.LANDSCAPE
        sec.page_width,sec.page_height=sec.page_height,sec.page_width
        sec.header.is_linked_to_previous=False
        sec.header.paragraphs[0].text='Independent header'
        sec.footer.is_linked_to_previous=False
        sec.footer.paragraphs[0].text='Independent footer'
        table=d.add_table(rows=3,cols=3)
        table.style='Light Shading Accent 1'
        table.cell(0,0).merge(table.cell(0,1)).text='Span'
        table.cell(1,0).merge(table.cell(2,0)).text='Rows'
        d.add_paragraph('References')
        d.add_paragraph('1. Reference text')
        d.save(self.src)

    def test_dispatch_checks_content(self):
        self.sample()
        self.assertEqual(route(self.src),'word')
        self.assertEqual(route(self.png),'png')
        self.png.write_bytes(b'not a PNG')
        with self.assertRaises(ValueError): route(self.png)

    def test_svg_doctype_refused(self):
        svg=self.root/'example.svg'
        svg.write_text('<svg xmlns="http://www.w3.org/2000/svg"/>')
        self.assertEqual(route(svg),'svg')
        svg.write_text('<!DOCTYPE svg><svg/>')
        with self.assertRaises(ValueError): route(svg)

    def test_rebuild(self):
        labels=[{'text':'Label','box':[60,12,27,12]}]
        with patch('png_rebuild.detect_words',return_value=(labels,'fixture')):
            report=convert(self.png,self.ppt,self.root)
        self.assertTrue(report['frame_mapped'])
        self.assertEqual(report['counts'],{'line':2,'rect':2,'curve':1,'marker':1,'text':1})
        deck=Presentation(self.ppt)
        self.assertEqual(deck.slide_width,6480000)
        shapes=deck.slides[0].shapes
        text=next(s for s in shapes if s.name.startswith('text '))
        r=text.text_frame.paragraphs[0].runs[0]
        self.assertEqual((r.text,r.font.name,r.font.size),('Label','Graphik',Pt(7)))
        marker=next(s for s in shapes if s.name.startswith('marker '))
        self.assertEqual(marker.width,marker.height)
        self.assertEqual(route(self.ppt),'native')
        with ZipFile(self.ppt) as package:
            self.assertNotIn(b'noGrp="1"',package.read('ppt/slides/slide1.xml'))

    def test_ocr_failure_retains_pixels(self):
        with patch('png_rebuild.detect_words',return_value=([],'offline')):
            report=convert(self.png,self.ppt,self.root)
        self.assertIsNotNone(report['residual_px'])
        self.assertNotIn('text',report['counts'])

    def test_unresolved_raster_exact(self):
        Image.new('RGB',(80,90),(135,135,135)).save(self.png)
        with patch('png_rebuild.detect_words',return_value=([],'offline')):
            report=convert(self.png,self.ppt,self.root)
        self.assertFalse(report['objects'])
        with ZipFile(self.ppt) as z:
            self.assertEqual(z.read('ppt/media/image1.png'),self.png.read_bytes())

    def test_refuse_stale_labels(self):
        j=self.root/'labels.json'
        j.write_text('{"sha256":"stale","labels":[]}')
        with self.assertRaises(ValueError): convert(self.png,self.ppt,self.root,j)
        self.assertFalse(self.ppt.exists())

    def test_word_sections(self):
        self.sample()
        before=self.src.read_bytes()
        stats=auto_word(self.src,self.dst,self.root)
        self.assertEqual(before,self.src.read_bytes())
        self.assertEqual(stats['sections'],2)
        self.assertEqual(stats['tables'],1)
        pkg=Docx(self.dst)
        root=pkg.trees[pkg.main]
        sections=list(root.iter(q('sectPr')))
        self.assertEqual([s.find(q('pgSz')).get(q('w')) for s in sections],['12240','15840'])
        self.assertEqual([s.find(q('lnNumType')).get(q('countBy')) for s in sections],['5','5'])
        self.assertTrue(list(root.iter(q('vMerge'))) and list(root.iter(q('gridSpan'))))
        p=list(root.iter(q('p')))
        self.assertEqual(p[2].find('.//'+q('rFonts')).get(q('ascii')),'Harding Text')
        self.assertEqual(p[3].find('.//'+q('outlineLvl')).get(q('val')),'2')
        self.assertIsNotNone(p[2].find('.//'+q('vertAlign')))
        self.assertIsNotNone(p[2].find('.//'+q('i')))
        self.assertIn('caption',stats['roles'][pkg.main])
        self.assertEqual(stats['roles'][pkg.main][-1],'references')
        self.assertEqual(docx_photos(self.dst)[0]['pic'].size,(400,300))

    def test_custom_font(self):
        self.sample()
        stats=auto_word(self.src,self.dst,self.root,word_font='Times New Roman')
        self.assertEqual(stats['word_fonts'],('Times New Roman','Times New Roman'))
        root=Docx(self.dst).trees['word/document.xml']
        self.assertEqual(next(root.iter(q('rFonts'))).get(q('ascii')),'Times New Roman')
        self.assertTrue(any(b.get(q('val'))=='1' for b in root.iter(q('b'))))

    def test_reject_stale_roles(self):
        self.sample()
        j=self.root/'stale.json'
        j.write_text('{"sha256":"wrong"}')
        with self.assertRaises(ValueError): auto_word(self.src,self.dst,self.root,j)
        self.assertFalse(self.dst.exists())

    def test_keep_input(self):
        self.sample()
        old=self.src.read_bytes()
        with self.assertRaises(FileExistsError): auto_word(self.src,self.src,self.root)
        self.assertEqual(old,self.src.read_bytes())


if __name__=='__main__':
    unittest.main()
