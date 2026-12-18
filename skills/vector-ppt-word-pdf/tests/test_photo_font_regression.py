"""No Office or manuscript files. Run with unittest or execute this file directly."""
import base64
import hashlib
import io
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

import numpy as np
import pikepdf as pk
import pymupdf as fitz
from lxml import etree as E
from PIL import Image

sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'scripts'))
import svg_picture_restore as s
import upres_pdf_photos as u
import pdf_space_font_swap as f


def png(im):
    b=io.BytesIO();im.save(b,'PNG');return b.getvalue()


def texture(w=400,h=400,channel=2):
    x,y=np.meshgrid(np.arange(w),np.arange(h));a=np.zeros((h,w,4),np.uint8);a[:,:,3]=255
    a[:,:,channel]=((95+60*np.sin(7*x/w)+55*np.cos(14*y/h))+((x//2+y//2)%2)*40).clip(0,255);return Image.fromarray(a)


def low(im,size):return im.resize(size,Image.Resampling.BOX)


def image(im,w=100,h=100,extra=''):
    return f'<image {extra} width="{w}" height="{h}" href="data:image/png;base64,{base64.b64encode(png(im)).decode()}"/>'


def svg(content,w=100,h=100):return f'<svg xmlns="{s.SVG[1:-1]}" width="1in" height="{h/w}in" viewBox="0 0 {w} {h}">{content}</svg>'.encode()


def deck(p,images):
    # Real OPC package, including slide layout, typed relationships and media.
    from pptx import Presentation
    from pptx.util import Inches
    prs=Presentation();slide=prs.slides.add_slide(prs.slide_layouts[6])
    for k,im in enumerate(images):slide.shapes.add_picture(io.BytesIO(png(im)), Inches(k), 0, Inches(1), Inches(1))
    prs.save(p)


def docx(p,parts,pt=(72,72)):
    # Build a loadable Word document with a genuine inline PNG fallback and SVG extension.
    from docx import Document
    from docx.shared import Pt
    from docx.opc.packuri import PackURI
    from docx.opc.part import Part
    from docx.opc.constants import RELATIONSHIP_TYPE
    d=Document();fallback=png(Image.new('RGB',(2,2),'white'))
    for i,data in enumerate(parts):
        shape=d.add_picture(io.BytesIO(fallback),width=Pt(pt[0]),height=Pt(pt[1]));blip=next(shape._inline.iter(s.A+'blip'))
        part=Part(PackURI(f'/word/media/img{i}.svg'),'image/svg+xml',data,d.part.package);rid=d.part.relate_to(part,RELATIONSHIP_TYPE.IMAGE)
        ext=E.SubElement(E.SubElement(blip,s.A+'extLst'),s.A+'ext',uri='{96DAC541-7B7A-43D3-8B79-37D633B846F1}');E.SubElement(ext,s.ASVG+'svgBlip').set(s.R+'embed',rid)
    d.save(p)


def pdf(p,ims,draws):
    with pk.new() as d:
        objs=[u.new_xobject(d,im,{}) for im in ims];pg=d.add_blank_page(page_size=(320,320));pg.Resources=pk.Dictionary(XObject=pk.Dictionary({'/I'+str(i):obj for i,obj in enumerate(objs)}));pg.Contents=d.make_stream('\n'.join(f'q {matrix} cm /I{i} Do Q' for i,matrix in draws).encode());d.Root.PageMode=pk.Name.UseOutlines;d.save(p)


class Fixture(unittest.TestCase):
    def setUp(self):
        temp=tempfile.TemporaryDirectory();self.addCleanup(temp.cleanup);self.dir=Path(temp.name);self.old=self.dir/'old';self.old.mkdir();self.new=self.dir/'new';self.new.mkdir();self.doc=self.dir/'in.docx';self.pdf=self.dir/'in.pdf';self.out=self.dir/'out.pdf';self.report=self.dir/'report.txt'
    def check_reject(self,fn,text):
        input_files={p:hashlib.sha256(p.read_bytes()).digest() for p in self.dir.iterdir() if p.is_file()}
        with self.assertRaisesRegex(ValueError,text):fn()
        self.assertFalse(self.out.exists());self.assertIn('UNCOVERED',self.report.read_text());self.assertEqual(input_files,{p:hashlib.sha256(p.read_bytes()).digest() for p in input_files})


class Svg(Fixture):
    def test_reordered_slides_use_visible_order(self):
        from pptx import Presentation
        from pptx.util import Inches
        prs=Presentation(); red,blue=texture(channel=0),texture()
        for im in (red,blue):
            slide=prs.slides.add_slide(prs.slide_layouts[6]);slide.shapes.add_picture(io.BytesIO(png(im)),0,0, Inches(1), Inches(1))
        ids=prs.slides._sldIdLst;ids.insert(0,ids[-1]);prs.save(self.doc)
        (self.old/'1.svg').write_bytes(svg(image(low(blue,(50,50)))))
        s.restore(self.doc,self.old,self.new,self.report,'{n}.svg',1200,.8,[1]);node=next(s.xml((self.new/'1.svg').read_bytes()).iter(s.SVG+'image'))
        self.assertEqual(s.read_image(s.raw_image(node)).tobytes(),blue.tobytes())

    def test_colour_and_native_detail(self):
        red=texture(channel=0);blue=texture();deck(self.doc,[red,blue]);(self.old/'1.svg').write_bytes(svg(image(low(blue,(50,50)))+image(low(red,(50,50)))))
        s.restore(self.doc,self.old,self.new,self.report,'{n}.svg',1200,.8,[1]);els=list(s.xml((self.new/'1.svg').read_bytes()).iter(s.SVG+'image'))
        self.assertEqual([s.pixel_id(s.read_image(s.raw_image(e))) for e in els],list(map(s.pixel_id,[blue,red])))
        self.assertIn('2/2',self.report.read_text())
    def test_tied_ppt_candidates(self):
        blue=texture();deck(self.doc,[blue,blue]);(self.old/'1.svg').write_bytes(svg(image(low(blue,(50,50)))))
        self.check_reject(lambda:s.restore(self.doc,self.old,self.new,self.report,'{n}.svg',1200,.8,[1]),'ambiguous');self.assertFalse((self.new/'1.svg').exists())
    def test_docx_duplicate_base64_two_scopes(self):
        src=low(texture(),(32,32));a=texture();b=texture(channel=0);olds=[]
        for k,col in enumerate([a,b]):
            old=svg(image(src)+f'<title>{k}</title>');new=svg(image(col)+f'<title>{k}</title>');olds.append(old);(self.old/f'{k}.svg').write_bytes(old);(self.new/f'{k}.svg').write_bytes(new)
        docx(self.doc,olds[::-1]);s.apply_docx(self.doc,self.old,self.new,self.out,self.report)
        with zipfile.ZipFile(self.out) as z:
            for k,im in enumerate([b,a]):self.assertEqual(s.raw_image(next(s.xml(z.read(f'word/media/img{k}.svg')).iter(s.SVG+'image'))),png(im))
        self.assertIn('2/2',self.report.read_text())
    def test_docx_duplicate_base64_no_identity(self):
        old=svg(image(texture()));docx(self.doc,[old,old]);
        for k in range(2):(self.old/f'{k}.svg').write_bytes(old);(self.new/f'{k}.svg').write_bytes(svg(image(texture(channel=k))))
        self.check_reject(lambda:s.apply_docx(self.doc,self.old,self.new,self.out,self.report),'ambiguous')
    def test_reserialized_part_explicit_map_still_rejects_ambiguous_node(self):
        import json
        im=texture();old=svg(image(im)+image(im));other=svg(image(im)+image(im)+'<title>Word</title>');(self.old/'x.svg').write_bytes(old);(self.new/'x.svg').write_bytes(svg(image(im)+image(texture(channel=0))));docx(self.doc,[other]);mapping=self.dir/'map.json';mapping.write_text(json.dumps({'x.svg':'word/media/img0.svg'}));self.check_reject(lambda:s.apply_docx(self.doc,self.old,self.new,self.out,self.report,mapping),'node identity')
    def test_duplicate_nodes_one_part(self):
        im=texture();old=svg(image(im)+image(im));red=texture(channel=0);new=svg(image(im)+image(red));(self.old/'x.svg').write_bytes(old);(self.new/'x.svg').write_bytes(new);docx(self.doc,[old]);s.apply_docx(self.doc,self.old,self.new,self.out,self.report)
        with zipfile.ZipFile(self.out) as z:self.assertEqual([s.raw_image(e) for e in s.xml(z.read('word/media/img0.svg')).iter(s.SVG+'image')],[png(im),png(red)])
    def test_instance_sizes_both_axes_cap(self):
        im=texture();deck(self.doc,[im]);data=svg('<defs>'+image(im,100,100,'id="a"')+'</defs><use href="#a" transform="scale(.1 .2)"/><use href="#a" transform="scale(2 2)"/>');(self.old/'1.svg').write_bytes(data);s.restore(self.doc,self.old,self.new,self.report,'{n}.svg',1200,.8,[1]);el=next(s.xml((self.new/'1.svg').read_bytes()).iter(s.SVG+'image'));self.assertEqual(s.read_image(s.raw_image(el)).size,(120,120));self.assertIn('LOW <300',self.report.read_text())


class PdfPhotos(Fixture):
    def run_restore(self):u.restore(self.doc,self.pdf,self.out,self.report)
    def forms(self, *, inherited=False, repeat=False, cut_bbox=False, outer_clip=False, missing=False, cycle=False):
        src=texture(360,360);docx(self.doc,[svg(image(src))]);small=low(src,(90,90))
        with pk.new() as d:
            pg=d.add_blank_page(page_size=(320,320));actual=u.new_xobject(d,small,{});decoy=u.new_xobject(d,texture(40,40,0),{})
            def form(ops,bbox,matrix,resources=None):
                o=d.make_stream(ops);o.Type=pk.Name.XObject;o.Subtype=pk.Name.Form;o.BBox=pk.Array(bbox);o.Matrix=pk.Array(matrix)
                if resources is not None:o.Resources=pk.Dictionary(XObject=pk.Dictionary(resources))
                return o
            child=form(b'q 0 0 1 1 re W n /Photo Do Q', [0,0,.8 if cut_bbox else 1,1],[2,0,0,3,0,0], None if inherited else ({} if missing else {'/Photo':actual}))
            outer=form(b'q /Child Do Q', [0,0,2,3], [3,0,0,2,0,0], {'/Child':child,'/Photo':actual if inherited else decoy})
            if cycle:child.Resources=pk.Dictionary(XObject=pk.Dictionary(Photo=outer))
            pg.Resources=pk.Dictionary(XObject=pk.Dictionary(Outer=outer,Photo=decoy));cmd=b'q 0 0 320 320 re W n 12 0 0 12 40 40 cm /Outer Do Q';pg.Contents=d.make_stream((b'0 0 80 320 re W n ' if outer_clip else b'')+cmd+(b' '+cmd if repeat else b''));d.save(self.pdf)
        return src
    def test_nested_form_local_resources_and_ctm(self):
        src=self.forms();self.run_restore();self.assertIn('/Outer > /Child > /Photo',self.report.read_text())
        with pk.open(self.out) as d:
            outer=d.pages[0].Resources.XObject.Outer
            self.assertEqual(s.pixel_id(u.pdf_rgba(outer.Resources.XObject.Child.Resources.XObject.Photo)),s.pixel_id(src));self.assertEqual(outer.Resources.XObject.Photo.Width,40)
    def test_nested_form_inherits_call_resources(self):
        src=self.forms(inherited=True);self.run_restore()
        with pk.open(self.out) as d:self.assertEqual(s.pixel_id(u.pdf_rgba(d.pages[0].Resources.XObject.Outer.Resources.XObject.Child.Resources.XObject.Photo)),s.pixel_id(src))
    def test_local_resources_not_merged(self):
        self.forms(missing=True);self.check_reject(self.run_restore,'unresolved scoped Do')
    def test_repeated_form_refused(self):
        self.forms(repeat=True);self.check_reject(self.run_restore,'repeated/shared Form')
    def test_form_bbox_cuts_image(self):
        self.forms(cut_bbox=True);self.check_reject(self.run_restore,'clip cuts image')
    def test_form_clips_inherit_parent_clip(self):
        self.forms(outer_clip=True);self.check_reject(self.run_restore,'clip cuts image')
    def test_cyclic_form_refused(self):
        self.forms(cycle=True);self.check_reject(self.run_restore,'cyclic/deep Form')
    def test_cli_rejects_with_nonzero_status(self):
        import subprocess
        src=texture();docx(self.doc,[svg(image(src))]);pdf(self.pdf,[low(src,(50,50))],[(0,'72 0 0 72 36 36'),(0,'72 0 0 72 140 40')]);result=subprocess.run([sys.executable,'-B',u.__file__,self.doc,self.pdf,self.out,self.report],capture_output=True);self.assertEqual(result.returncode,2,result.stderr);self.assertFalse(self.out.exists());self.assertIn('shared xref',self.report.read_text())
    def test_real_cap_native_and_low_ppi(self):
        src=texture(2048,2048);docx(self.doc,[svg(image(src))]);pdf(self.pdf,[low(src,(128,128))],[(0,'72 0 0 72 36 36')]);self.run_restore()
        with pk.open(self.out) as d:
            result=u.pdf_rgba(d.pages[0].Resources.XObject.I0);self.assertEqual(s.pixel_id(result),s.pixel_id(src.resize((1200,1200),Image.Resampling.LANCZOS)));self.assertEqual(str(d.Root.PageMode),'/UseOutlines')
        self.assertIn('1200.00, 1200.00',self.report.read_text())
    def test_small_source_not_interpolated(self):
        src=texture(96,96);docx(self.doc,[svg(image(src))]);pdf(self.pdf,[low(src,(48,48))],[(0,'72 0 0 72 36 36')]);self.run_restore();self.assertIn('LOW <300',self.report.read_text())
        with pk.open(self.out) as d:self.assertEqual(u.pdf_rgba(d.pages[0].Resources.XObject.I0).size,(96,96))
    def test_flattened_alpha_rejected(self):
        src=texture(100,100);src.paste((0,0,0,0),(0,0,10,10));flat=Image.alpha_composite(Image.new('RGBA',src.size,'white'),src);docx(self.doc,[svg(image(src))]);pdf(self.pdf,[flat],[(0,'72 0 0 72 36 36')]);self.check_reject(self.run_restore,'alpha')
    def test_true_alpha_survives_stream_and_render(self):
        src=texture();src.paste((0,0,0,0),(0,0,80,80));docx(self.doc,[svg(image(src))]);pdf(self.pdf,[low(src,(100,100))],[(0,'72 0 0 72 36 36')]);self.run_restore()
        with pk.open(self.out) as d:self.assertEqual(s.pixel_id(u.pdf_rgba(d.pages[0].Resources.XObject.I0)),s.pixel_id(src))
        for p in [self.pdf,self.out]:
            with fitz.open(p) as r:
                rendered=r[0].get_pixmap();self.assertEqual(rendered.pixel(39,215),(255,255,255));self.assertNotEqual(rendered.pixel(67,246),(255,255,255))
    def test_tied_sources_not_success(self):
        src=texture();docx(self.doc,[svg(image(src)+image(src))]);pdf(self.pdf,[low(src,(50,50))],[(0,'72 0 0 72 36 36')]);self.check_reject(self.run_restore,'ambiguous')
    def test_shared_xref_not_verified_by_one_good_use(self):
        src=texture();docx(self.doc,[svg(image(src))]);pdf(self.pdf,[low(src,(50,50))],[(0,'72 0 0 72 36 36'),(0,'36 0 0 36 110 110')]);self.check_reject(self.run_restore,'shared xref')
    def test_unmatched_source_counted(self):
        src=texture();docx(self.doc,[svg(image(src)+image(texture(channel=0)))]);pdf(self.pdf,[low(src,(50,50))],[(0,'72 0 0 72 36 36')]);self.check_reject(self.run_restore,'uncovered DOCX')
    def test_anonymous_href2_clip_hv_and_relative(self):
        src=texture(100,100);data=svg('<defs><clipPath id="c"><path d="M0 0 H100 v50 h-100 Z"/></clipPath>'+image(src,100,100,'id="ref"')+'</defs>'+image(src)+image(src)+'<use href="#ref" clip-path="url(#c)"/>');v=u.svg_photos(data,'fig');self.assertEqual(len({x['tag'] for x in v}),3);self.assertTrue(any(x['box']==(0,0,100,50) for x in v))
        with self.assertRaisesRegex(ValueError,'clip'):u.svg_photos(data.replace(b'H100 v50 h-100',b'C100 0 100 50 0 50'),'fig')
    def test_clipped_pdf_source_pixels(self):
        src=texture();data=svg('<defs><clipPath id="c"><path d="M0 0 H100 V50 H0 Z"/></clipPath></defs>'+image(src,100,100,'clip-path="url(#c)"'));docx(self.doc,[data]);part=src.crop((0,0,400,200));pdf(self.pdf,[low(part,(80,40))],[(0,'72 0 0 36 36 36')]);self.run_restore()
        with pk.open(self.out) as d:self.assertEqual(s.pixel_id(u.pdf_rgba(d.pages[0].Resources.XObject.I0)),s.pixel_id(part))
    def test_lost_svg_crop_is_not_accepted_as_full(self):
        src=texture();data=svg('<defs><clipPath id="c"><rect width="100" height="50"/></clipPath></defs>'+image(src,100,100,'clip-path="url(#c)"'));docx(self.doc,[data]);pdf(self.pdf,[low(src,(80,80))],[(0,'72 0 0 72 36 36')]);self.check_reject(self.run_restore,'crop')
    def test_extra_pdf_clip_is_uncovered(self):
        src=texture();docx(self.doc,[svg(image(src))]);pdf(self.pdf,[low(src,(80,80))],[(0,'72 0 0 72 36 36')]);draft=self.dir/'synthetic-clipped.pdf'
        with pk.open(self.pdf) as d:
            pg=d.pages[0];pg.Contents=d.make_stream(b'0 0 70 320 re W n '+pg.Contents.read_bytes());d.save(draft)
        self.pdf=draft;self.check_reject(self.run_restore,'clip cuts image')
    def test_rotation_reports_two_axes(self):
        src=texture(600,150);docx(self.doc,[svg(image(src))]);pdf(self.pdf,[src],[(0,'0 36 -144 0 200 30')]);self.check_reject(self.run_restore,'transform');self.assertIn('1200.00, 75.00',self.report.read_text())
    def test_consistency_of_placements(self):
        a=texture();b=texture(channel=0);data=svg(image(a,50,50)+image(b,50,50,'x="50"'));docx(self.doc,[data]);pdf(self.pdf,[low(a,(50,50)),low(b,(50,50))],[(0,'36 0 0 36 40 40'),(1,'36 0 0 36 96 40')]);self.check_reject(self.run_restore,'inconsistent')


class Font(Fixture):
    def prepare(self,content,extra_page=None):
        with pk.new() as d:
            def font(name):return d.make_indirect(pk.Dictionary(Type=pk.Name.Font,Subtype=pk.Name.Type1,BaseFont=pk.Name(name),Encoding=pk.Name.WinAnsiEncoding,FirstChar=32,LastChar=32,Widths=pk.Array([250])))
            fonts=d.make_indirect(pk.Dictionary({'/F:Body':font('/Helvetica'),'/F:Target':font('/Times-Roman')}));res=d.make_indirect(pk.Dictionary(Font=fonts));pg=d.add_blank_page(page_size=(160,100));pg.Resources=res;pg.Contents=d.make_stream(content)
            if extra_page:
                pg=d.add_blank_page(page_size=(160,100));pg.Resources=res;pg.Contents=d.make_stream(extra_page)
            d.Root.PageMode=pk.Name.UseOutlines;d.save(self.pdf)
    def run_swap(self):f.swap(self.pdf,self.out,self.report,'Helvetica','Times')
    def test_punctuation_resource_visible_never_removed(self):
        self.prepare(b'BT /F:Body 12 Tf 20 30 Td (VISIBLE) Tj ET');self.check_reject(self.run_swap,'visible');
        with pk.open(self.pdf) as d:self.assertIn('/F:Body',d.pages[0].Resources.Font)
    def test_real_escaped_name_and_string_swapped(self):
        self.prepare(b'BT /F#3ABody 12 Tf 20 30 Td [(\\040) 0 <20>] TJ ET\nBT /F:Target 12 Tf 30 40 Td (VISIBLE) Tj ET');self.run_swap()
        with pk.open(self.out) as d:
            self.assertNotIn('/F:Body',d.pages[0].Resources.Font);self.assertIn('/F:Target',d.pages[0].Resources.Font);self.assertEqual(str(d.Root.PageMode),'/UseOutlines')
        with fitz.open(self.out) as d:self.assertIn('VISIBLE',d[0].get_text())
    def test_shared_page_dict_visible_other_page(self):
        self.prepare(b'BT /F:Body 12 Tf ( ) Tj ET',b'BT /F:Body 12 Tf 20 30 Td (VISIBLE) Tj ET');self.check_reject(self.run_swap,'visible')
    def test_inherited_font_use(self):
        self.prepare(b'BT /F:Body 12 Tf ( ) Tj ET BT (VISIBLE) Tj ET');self.check_reject(self.run_swap,'inherited')
    def test_collision_does_not_touch_input(self):
        self.prepare(b'BT /F:Body 12 Tf ( ) Tj ET');before=self.pdf.read_bytes()
        with self.assertRaises(ValueError):f.swap(self.pdf,self.pdf,self.report)
        self.assertEqual(self.pdf.read_bytes(),before)


if __name__=='__main__':unittest.main(verbosity=2)
