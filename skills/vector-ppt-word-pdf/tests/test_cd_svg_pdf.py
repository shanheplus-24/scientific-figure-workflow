"""Independent synthetic regressions; no Office, installed-font writes or manuscript inputs.
Run: python test_cd_svg_pdf.py -v (dependencies on PYTHONPATH as for the CLI tools).
"""
import base64
import io
import os
import subprocess
import sys
import tempfile
import unittest
import zipfile
from collections import Counter
from pathlib import Path
from unittest.mock import patch
import numpy as np
import pikepdf as pk
import pymupdf as mu
from lxml import etree as E
from PIL import Image
from fontTools.fontBuilder import FontBuilder
from fontTools.pens.ttGlyphPen import TTGlyphPen

SCRIPTS=Path(__file__).resolve().parents[1]/'scripts'; sys.path.insert(0,str(SCRIPTS))
import pdf_audit as audit
import ppt_export_svg as export
import ppt_symbol_font as symbol
import pptx_font_coverage as coverage
import prep_word_svgs as prep
import svg_audit as svg
import svg_glyph_fit as glyph
import svg_ppt_export_fix as fix
import svg_transplant_text as transplant

NS='http://www.w3.org/2000/svg'; A='http://schemas.openxmlformats.org/drawingml/2006/main'

def picture(body): return f'<svg xmlns="{NS}" width="96" height="96" viewBox="0 0 96 96">{body}</svg>'.encode()

def fakefont(path):
    chars=' ABCD125.xz'; names=['.notdef']+[f'g{ord(c)}' for c in chars]; f=FontBuilder(1000,isTTF=True); f.setupGlyphOrder(names)
    f.setupCharacterMap({ord(c):f'g{ord(c)}' for c in chars}); outlines={}
    for name in names:
        pen=TTGlyphPen(None)
        if name!='g32':
            pen.moveTo((0,0)); pen.lineTo((400,0)); pen.lineTo((200,500)); pen.closePath()
        outlines[name]=pen.glyph()
    f.setupGlyf(outlines); f.setupHorizontalMetrics({g:(500,0) for g in names}); f.setupHorizontalHeader(ascent=800,descent=-200)
    f.setupNameTable({'familyName':'Specimen','styleName':'Regular','uniqueFontIdentifier':'SpecimenRegular','fullName':'Specimen','psName':'Specimen'}); f.setupOS2(sTypoAscender=800,sTypoDescender=-200,usWinAscent=800,usWinDescent=200); f.setupPost(); f.setupMaxp(); f.save(path)

def png(size=(96,96)):
    buf=io.BytesIO(); Image.new('RGB',size,'blue').save(buf,'PNG'); return buf.getvalue()

def presentation(z,order):
    p='http://schemas.openxmlformats.org/presentationml/2006/main'; r='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    z.writestr('ppt/presentation.xml',f'<p:presentation xmlns:p="{p}" xmlns:r="{r}"><p:sldIdLst>'+''.join(f'<p:sldId id="{255+n}" r:id="rel{n}"/>' for n in order)+'</p:sldIdLst></p:presentation>')
    z.writestr('ppt/_rels/presentation.xml.rels','<Relationships>'+''.join(f'<Relationship Type="{r}/slide" Id="rel{n}" Target="slides/slide{n}.xml"/>' for n in order)+'</Relationships>')


def docx(path,figure):
    with zipfile.ZipFile(path,'x') as z:
        z.writestr('word/media/figure.svg',figure)
        z.writestr('word/document.xml','<w:document xmlns:w="urn:test" xmlns:f="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:s="http://schemas.microsoft.com/office/drawing/2016/SVG/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:drawing><f:inline><f:extent cy="914400" cx="914400"/><s:svgBlip r:embed="figure"/></f:inline></w:drawing></w:document>')
        z.writestr('word/_rels/document.xml.rels','<Relationships><Relationship Target="media/figure.svg" Id="figure"/></Relationships>')

class Case(unittest.TestCase):
    def setUp(self):
        d=tempfile.TemporaryDirectory(); self.addCleanup(d.cleanup); self.d=Path(d.name); self.font=self.d/'specimen.ttf'; fakefont(self.font)
    def cli(self,script,*args,success=None,opt=False):
        env=os.environ.copy(); env.update(PYTHONPATH=os.pathsep.join(str(p) for p in sys.path if p),PYTHONIOENCODING='utf-8',PYTHONDONTWRITEBYTECODE='1',OPENBLAS_NUM_THREADS='1')
        p=subprocess.run([sys.executable,*(['-O'] if opt else []),str(SCRIPTS/(script+'.py')),*map(str,args)],capture_output=True,text=True,encoding='utf-8',env=env,timeout=60)
        if success is not None: self.assertEqual(p.returncode==0,success,p.stdout+p.stderr)
        return p
    def prepare_pdf(self,name='base',text='1.25',invisible=False):
        path=self.d/(name+'.pdf'); mem=mu.open(); p=mem.new_page(width=450,height=450); p.insert_text((30,80),text,fontname='Specimen',fontfile=str(self.font),fontsize=12,render_mode=3 if invisible else 0); mem.set_toc([[1,'Chapter',1]]); raw=mem.tobytes(); mem.close()
        with pk.open(io.BytesIO(raw)) as pdf:
            page=pdf.pages[0]; D,N,Ar=pk.Dictionary,pk.Name,pk.Array
            tree=pdf.make_indirect(D(Type=N.StructTreeRoot)); elem=pdf.make_indirect(D(Type=N.StructElem,S=N.P,P=tree,Pg=page.obj,K=0));tree.K=Ar([elem]); tree.ParentTree=D(Nums=Ar([0,Ar([elem])]))
            pdf.Root.StructTreeRoot=tree; pdf.Root.MarkInfo=D(Marked=True); pdf.Root.Lang='en-US'; page.obj.StructParents=0
            page.contents_add(b'/P <</MCID 0>> BDC',prepend=True); page.contents_add(b'EMC'); pdf.save(path)
        return path

class PptTests(Case):
    def test_run_boundary_and_expected_count(self):
        xml=f'<s xmlns:a="{A}"><a:p><a:r><a:rPr/><a:t>FIRST</a:t></a:r><a:r><a:rPr lang="en-US"/><a:t xml:space="preserve"> x∥z &amp; </a:t></a:r></a:p></s>'
        z=self.d/'input.pptx'; out=self.d/'out.pptx'
        with zipfile.ZipFile(z,'w') as f: presentation(f,[2,1]); f.writestr('ppt/slides/slide1.xml',xml.replace('FIRST','DECOY')); f.writestr('ppt/slides/slide2.xml',xml); f.writestr('keep.bin',bytes(range(30)))
        original=z.read_bytes(); self.cli('ppt_symbol_font',z,out,1,'∥','A & B',2,success=False,opt=True); self.assertFalse(out.exists()); self.assertEqual(z.read_bytes(),original)
        self.cli('ppt_symbol_font',z,out,1,'∥','A & B',1,success=True,opt=True)
        with zipfile.ZipFile(out) as f:
            root=E.fromstring(f.read('ppt/slides/slide2.xml')); self.assertEqual(f.read('ppt/slides/slide1.xml'),xml.replace('FIRST','DECOY').encode()); self.assertEqual([t.text for t in root.iter('{'+A+'}t')],['FIRST',' x','∥','z & ']); self.assertEqual(root.xpath('//@typeface'),['A & B']*4); self.assertEqual(f.read('keep.bin'),bytes(range(30)))
        self.cli('ppt_symbol_font',z,z,1,'∥','X',1,success=False); self.assertEqual(z.read_bytes(),original)
    def test_attributed_text_and_shape_scope(self):
        z=self.d/'coverage.pptx'; xml=f'<s xmlns:a="{A}"><a:p><a:r><a:rPr><a:latin typeface="Specimen"/></a:rPr><a:t xml:space="preserve"> A∥</a:t></a:r></a:p></s>'
        with zipfile.ZipFile(z,'w') as f:presentation(f,[1]); f.writestr('ppt/slides/slide1.xml',xml)
        r=self.cli('pptx_font_coverage',z,'--font-dir',self.d,success=False); self.assertIn('U+2225',r.stdout); self.assertIn('3',r.stdout)
    def test_transplant_text_and_nested_tspan(self):
        first=picture('<text x="1" font-family="F">one<tspan>1</tspan></text><rect width="2"/>'); second=first.replace(b'one',b'two').replace(b'>1</',b'>2</'); out=transplant.transplant(first,second)
        self.assertEqual(''.join(E.fromstring(out)[0].itertext()),'two2')
        with self.assertRaises(ValueError): transplant.transplant(first,second.replace(b'width="2"',b'width="3"'))
    def test_export_grid_is_not_image_density(self):
        p=self.d/'sample.svg'; data=f'<svg xmlns="{NS}" width="96" height="48"><image href="data:image/png;base64,abc"/></svg>'.encode(); p.write_bytes(data)
        with self.assertRaises(ValueError): export.fix_root(p,500)
        self.assertEqual(p.read_bytes(),data); self.assertEqual(export.fix_root(p,500,(72,36),True),(500.,250.)); self.assertIn(b'25.400000000mm',p.read_bytes())
    def test_native_export_never_reads_mixed_range_geometry(self):
        class Mixed:
            def Export(self,path,format_id):
                if format_id!=6: raise ValueError('expected SVG')
                Path(path).write_text(f'<svg xmlns="{NS}" width="209" height="184"><g transform="translate(-5 -10)"><rect x="9" y="20" width="3" height="7"/></g></svg>')
            def __getattr__(self,key): raise AssertionError('mixed geometry read: '+key)
        p=self.d/'out.svg'; grid=export.export_native(Mixed(),p,500); root=E.fromstring(p.read_bytes()); self.assertAlmostEqual(svg.length(root.get('width')),209); self.assertAlmostEqual(svg.length(root.get('height')),184); np.testing.assert_allclose(grid,(209*500/96,184*500/96)); self.assertEqual(root[0][0].get('transform'),'translate(-5 -10)')
    def test_slide_identity_and_unique_match(self):
        self.assertEqual(fix.text_overlap(picture('<text>A</text>'),'unrelated'),0); self.assertEqual(fix.text_overlap(picture('<text>word</text><text>word</text>'),'word'),.5)
        z=self.d/'test.docx'; ppt=self.d/'test.pptx'; dst=self.d/'out.docx'; log=self.d/'log.txt'; docx(z,picture('<text font-size="9" font-family="Specimen">ABCD</text>'))
        def slide(s):return f'<p xmlns:a="{A}"><a:r><a:rPr sz="700"/><a:t xml:space="preserve">{s}</a:t></a:r></p>'
        for one,two,ok in [('other','ABCD',False),('ABCD','ABCD',False),('ABCD','other',True)]:
            with zipfile.ZipFile(ppt,'w') as f: presentation(f,[1,2]); f.writestr('ppt/slides/slide1.xml',slide(one)); f.writestr('ppt/slides/slide2.xml',slide(two))
            r=self.cli('svg_ppt_export_fix',z,ppt,dst,log,success=ok,opt=True); self.assertEqual(dst.exists(),ok); self.assertEqual(log.exists(),ok)
            if not ok:self.assertIn('UNVERIFIED',r.stderr)
        with zipfile.ZipFile(dst) as f:self.assertIn(b'9.3333',f.read('word/media/figure.svg'))

class SvgTests(Case):
    def test_scalar_partial_and_complete_x(self):
        fonts=prep.FontIndex([self.font]); data=picture('<text font-family="Specimen" font-size="12" x="10">ABCD</text>')
        def prepare(b):return prep.prep_svg(b,fonts,Counter(),Counter(),'figure',True,'auto',1,(96,96))
        first=prepare(data); self.assertEqual(E.fromstring(first)[0].get('x'),'10 16 22 28'); self.assertEqual(first,prepare(first))
        self.assertEqual(E.fromstring(prepare(data.replace(b'x="10"',b'x="10,19"')))[0].get('x'),'10 19 25 31')
        frac=E.fromstring(prepare(data.replace(b'font-size="12"',b'font-size="9.3333" y="12"')))[0]; self.assertEqual(frac.get('y'),'36'); self.assertEqual(frac.get('x').split()[0],'30')
    def test_prep_refuses_partial_or_colliding_output(self):
        src=self.d/'in.docx'; out=self.d/'out.docx'; log=self.d/'log'; docx(src,picture('<text font-size="12" font-family="Specimen"><tspan>A</tspan></text>')); original=src.read_bytes()
        self.cli('prep_word_svgs',src,out,log,'--font-dir',self.d,success=False); self.assertFalse(out.exists()); self.assertFalse(log.exists()); self.cli('prep_word_svgs',src,out,src,'--font-dir',self.d,success=False); self.assertEqual(src.read_bytes(),original)
    def test_instances_axes_and_tspan(self):
        href='data:image/png;base64,'+base64.b64encode(png((600,600))).decode(); data=picture(f'<defs><image id="img" width="96" height="96" href="{href}"/></defs><use href="#img"/><use href="#img" transform="scale(4)"/><text font-family="Specimen" font-size="7pt">A<tspan style="font-family:Arial;font-size:24px">B</tspan>C</text>')
        runs,pics,_,issues=svg.inspect_svg(data); self.assertFalse(issues); self.assertEqual(pics,[(600,600),(150,150)]); self.assertEqual([(x[0],round(x[1],8),x[2]) for x in runs],[('Specimen',7,'A'),('Arial',18,'B'),('Specimen',7,'C')]); f=self.d/'figure.svg'; f.write_bytes(data)
        r=self.cli('svg_audit',f,'--allow','Specimen','--font-dir',self.d,'--expect-pt','7',success=False); self.assertIn('150.0',r.stdout); self.assertIn('18.000',r.stdout)
    def test_clean_svg_and_unresolved_use(self):
        f=self.d/'clean.svg'; f.write_bytes(picture('<text font-family="Specimen" font-size="7pt">A</text>')); self.cli('svg_audit',f,'--allow','Specimen','--expect-pt','7',success=True)
        f.write_bytes(picture('<use href="#missing"/>')); self.cli('svg_audit',f,success=False)
    def test_outline_width_and_unmatched_stroked_geometry(self):
        data=picture('<path stroke="black" d="M1 1L2 2"/>\n<text font-family="Specimen" font-size="9" fill-opacity="0">AB</text>'); notes=[]
        result,_,_=fix.fix_svg(data,{7},{'AB':1905},prep.FontIndex([]),Counter(),notes,'figure'); self.assertFalse(notes); self.assertEqual(E.fromstring(result)[0].get('stroke-width'),'0.2')
        notes=[]; fix.fix_svg(data,{7},{},prep.FontIndex([]),Counter(),notes,'figure'); self.assertTrue(notes)
    def test_successful_docx_preprocessing_and_collision(self):
        z=self.d/'figure.docx'; out=self.d/'prepared.docx'; log=self.d/'prep.log'; docx(z,picture('<text font-size="12" font-family="Specimen" x="10">AB</text>'))
        self.cli('prep_word_svgs',z,out,log,'--font-dir',self.d,success=True)
        with zipfile.ZipFile(out) as package:
            r=E.fromstring(package.read('word/media/figure.svg')); self.assertEqual(r.get('width'),'768'); self.assertEqual(r[0].get('x'),'10 16')
        prev=out.read_bytes(); self.cli('prep_word_svgs',z,out,log,'--font-dir',self.d,success=False); self.assertEqual(out.read_bytes(),prev)
    def test_visible_glyph_id_and_fixed_scale(self):
        want=[(c,'Specimen',np.array(xy),np.array([1.,0.])) for c,xy in zip('ABCD',[(0,0),(5,0),(0,8),(5,8)])]; maps={'specimen':{ord(c):i for i,c in enumerate('ABCD',10)}}
        trace=[(32,i,maps,q+30,v) for i,(_,_,q,v) in enumerate(want,10)]
        self.assertLess(max(glyph.match(want,trace)),1e-7)
        for bad in [[(c,10,m,p,d) for c,_,m,p,d in trace],[(c,i,m,p*[3,2],d) for c,i,m,p,d in trace],trace+trace,trace[:-1]]:
            with self.assertRaises(ValueError): glyph.match(want,bad)
    def test_real_pdf_glyph_trace(self):
        p=self.prepare_pdf(text='ABCD'); z=self.d/'figure.docx'; docx(z,picture('<text x="0 8 16 24" font-family="Specimen" font-size="16">ABCD</text>')); self.cli('svg_glyph_fit',z,'figure.svg',1,p,success=True)
        hidden=self.prepare_pdf('hidden',text='ABCD',invisible=True); self.cli('svg_glyph_fit',z,'figure.svg',1,hidden,success=False)

class PdfTests(Case):
    def test_pass_positive_and_invisible_failure(self):
        src=self.prepare_pdf(); r=self.cli('pdf_audit',src,'--allow','Specimen','--ref',src,success=True); self.assertIn('catalog/metadata ok',r.stdout)
        hidden=self.prepare_pdf('hidden',invisible=True); r=self.cli('pdf_audit',hidden,'--allow','Specimen','--ref',hidden,success=False); self.assertIn('invisible',r.stdout)
    def test_embedded_regularitalic_face_identity(self):
        from fontTools.ttLib import TTFont
        path=self.d/'italic.ttf'
        with TTFont(self.font) as font:
            for record in font['name'].names:
                if record.nameID in (2,4,6):
                    name={2:'Italic',4:'Specimen Regular Italic',6:'Specimen-RegularItalic'}[record.nameID]
                    record.string=name.encode(record.getEncoding())
            font['head'].macStyle|=2; font['post'].italicAngle=-12; font['OS/2'].fsSelection=(font['OS/2'].fsSelection & ~64)|1
            font.save(path)
        mem=mu.open(); page=mem.new_page(); page.insert_text((12,40),'ABCD',fontname='ItalicFace',fontfile=str(path)); buf=mem.tobytes(); mem.close()
        with pk.open(io.BytesIO(buf)) as doc:
            doc.pages[0].Resources.Font['/ItalicFace'].BaseFont=pk.Name('/ABCDEF+Specimen-RegularItalic'); path=self.d/'italic.pdf'; doc.save(path)
        with mu.open(path) as doc:
            out=[]; self.assertFalse(audit.fonts_section(doc,['specimen'],['Specimen'],[],out),' '.join(out))
            self.assertFalse(audit.embedded_family_face(doc,doc[0].get_fonts()[0][0],'Specimen-Impostor',['specimen']))
    def test_bad_marked_content_id(self):
        src=self.prepare_pdf(); b=self.d/'wrong.pdf'
        with pk.open(src) as p:
            for stream in p.pages[0].obj.Contents:
                data=stream.read_bytes()
                if b'MCID' in data: stream.write(data.replace(b'MCID 0',b'MCID 1'))
            p.save(b)
        self.assertNotEqual(audit.semantic_parts(src)['p1 marked content'],audit.semantic_parts(b)['p1 marked content'])
        with mu.open(b) as d:
            out=[]; self.assertTrue(audit.catalog_section(d,b,out,'en-US',False)); self.assertIn('structure bindings',' '.join(out))
    def test_reference_complete_unicode(self):
        a=self.prepare_pdf(); b=self.prepare_pdf('changed','125')
        with mu.open(b) as doc:
            out=[]; self.assertTrue(audit.ref_section(doc,str(a),out)); self.assertIn('differing pages [1]',out[0])
    def test_reference_semantic_objects(self):
        src=self.prepare_pdf(); a=self.d/'links.pdf'; D,N,Ar=pk.Dictionary,pk.Name,pk.Array
        with pk.open(src) as p:
            p.pages[0].obj.Annots=Ar([D(Type=N.Annot,Subtype=N.Link,Rect=Ar([0,0,50,10]),A=D(S=N.GoToR,F='A.pdf',D=Ar([0,N.Fit]))) ]); p.attachments['equation.xml']=b'<m>A</m>'; p.docinfo['/Custom']='first'; p.save(a)
        expected=audit.semantic_parts(a)
        for i,(key,edit) in enumerate([('p1 links',lambda p:setattr(p.pages[0].obj.Annots[0].A,'F','B.pdf')),('/Outlines',lambda p:setattr(p.Root.Outlines.First,'Title','Different title')),('attachments',lambda p:p.attachments.__setitem__('equation.xml',b'<m>B</m>')),('/PageMode',lambda p:setattr(p.Root,'PageMode',N.UseOutlines)),('/StructTreeRoot',lambda p:setattr(p.Root.StructTreeRoot.K[0],'S',N.H1)),('Info',lambda p:p.docinfo.__setitem__('/Custom','changed')),('/Metadata',lambda p:setattr(p.Root,'Metadata',p.make_stream(b'<metadata>changed</metadata>')))]):
            with self.subTest(key=key):
                b=self.d/f'variant{i}.pdf'
                with pk.open(a) as p: edit(p); p.save(b,fix_metadata_version=False)
                self.assertNotEqual(expected[key],audit.semantic_parts(b)[key]); self.cli('pdf_audit',b,'--allow','Specimen','--ref',a,success=False)
    def test_missing_tag_tree_and_custom_metadata(self):
        src=self.prepare_pdf(); b=self.d/'missing.pdf'
        with pk.open(src) as p: del p.Root['/StructTreeRoot']; p.docinfo['/Workflow']='Python'; p.save(b)
        with mu.open(b) as doc:
            out=[]; self.assertTrue(audit.catalog_section(doc,b,out,'en-US',False)); self.assertIn('Workflow',' '.join(out)); self.assertIn('structure tree',' '.join(out))
    def test_rotated_image_low_and_high_axes(self):
        d=mu.open(); p=d.new_page(); p.insert_image(mu.Rect(10,10,298,82),stream=png((1200,300)),rotate=90,keep_proportion=False); out=[]
        self.assertTrue(audit.photo_section(d,300,out,1200)); self.assertIn('1200.0 x 75.0',' '.join(out)); d.close()
    def test_form_stroke_without_cm(self):
        pth=self.d/'form.pdf'; pdf=pk.new(); page=pdf.add_blank_page(); form=pdf.make_stream(b'0.872 w 10 10 m 20 20 l S'); form.Type=pk.Name.XObject; form.Subtype=pk.Name.Form; form.BBox=[0,0,100,100]; page.Resources.XObject=pk.Dictionary({'/My:Form':form}); page.Contents=pdf.make_stream(b'/My:Form Do'); pdf.save(pth); pdf.close()
        with mu.open(pth) as d:
            out=[]; self.assertTrue(audit.stroke_section(d,out,8)); self.assertIn('~0.872 pt pages [1]',out[0])
    def test_render_tiny_change_count_and_identity(self):
        src=self.prepare_pdf(); other=self.d/'other.pdf'
        with mu.open(src) as d: d[0].insert_text((200,200),'.',fontsize=7); d.save(other)
        self.cli('pdf_render_diff',src,src,150,success=True); r=self.cli('pdf_render_diff',src,other,150,'1',success=False); self.assertIn('p1:',r.stdout)
        more=self.d/'more.pdf'
        with mu.open(src) as d: d.new_page(); d.save(more)
        self.cli('pdf_render_diff',src,more,72,success=False)

if __name__=='__main__': unittest.main()
