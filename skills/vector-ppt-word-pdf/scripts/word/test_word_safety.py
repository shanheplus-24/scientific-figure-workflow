"""Offline C audit regression tests. No Office instance or installed font is used."""
import contextlib
import io
import json
import os
import subprocess
import tempfile
import types
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch,Mock
from PIL import Image
from lxml import etree as E
from test_word_unify import make_doc,unify,Refusal
from wordcommon import W,M,q
from word_safety import Docx,CT,PR,R,dump,xml,outputs
import core_props,docx_text_compare,docx_sanity,math_glyph_check,word_com_guard,word_export_pdf,word_insert_svgs,word_svg_fallback as fallback
from word_svg_fallback import A,PIC,ASVG,WP


def rebuild(src,dst,replacements,added=None):
    with zipfile.ZipFile(src) as z: data={n:z.read(n) for n in z.namelist()}
    for n,(old,new) in replacements.items():
        if isinstance(old,str): old,new=old.encode(),new.encode()
        if old not in data[n]: raise AssertionError(old)
        data[n]=data[n].replace(old,new)
    data.update(added or {})
    with zipfile.ZipFile(dst,'w',zipfile.ZIP_DEFLATED) as z:
        for n,v in data.items(): z.writestr(n,v)


def add_parts(src,dst,parts,replace=None):
    # (name, content type, relationship suffix, payload); source names canonical in these fixtures.
    with zipfile.ZipFile(src) as z: ct=xml(z.read('[Content_Types].xml')); rr=xml(z.read('word/_rels/document.xml.rels'))
    data={}
    for i,(n,typ,kind,payload) in enumerate(parts):
        E.SubElement(ct,'{%s}Override'%CT,PartName='/word/'+n,ContentType=typ)
        E.SubElement(rr,'{%s}Relationship'%PR,Id=f'ex{i}',Type=R+'/'+kind,Target=n); data['word/'+n]=payload
    data.update({'[Content_Types].xml':dump(ct),'word/_rels/document.xml.rels':dump(rr)})
    rebuild(src,dst,replace or {},data)


def wtype(k): return 'application/vnd.openxmlformats-officedocument.wordprocessingml.'+k+'+xml'


class SafetyTests(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory(); self.addCleanup(self.temp.cleanup); self.root=Path(self.temp.name)
        self.src=self.root/'in.docx'; self.dst=self.root/'out.docx'; self.roles=self.root/'roles.json'; self.log=self.root/'log.txt'; make_doc(self.src)

    def roleset(self,r): self.roles.write_text(json.dumps(r),encoding='utf-8')

    def test_orphan_dangling_relationship_field_and_bookmark(self):
        with zipfile.ZipFile(self.dst,'w') as z: z.writestr('orphan.xml','<ok/>')
        with self.assertRaises(ValueError): docx_sanity.main(self.dst)
        for part,old,new in [('word/_rels/document.xml.rels','styles.xml','no.xml'),('word/document.xml','w:bookmarkEnd w:id="4"','w:bookmarkEnd w:id="9"'),('word/document.xml','<w:t>Hello','<w:fldChar w:fldCharType="begin"/><w:t>Hello')]:
            rebuild(self.src,self.dst,{part:(old,new)})
            with self.assertRaises(ValueError): Docx(self.dst)

    def test_semantic_diffs_all_views(self):
        content='<w:p><w:bookmarkStart w:id="1" w:name="A"/><w:bookmarkEnd w:id="1"/><w:bookmarkStart w:id="2" w:name="B"/><w:bookmarkEnd w:id="2"/><w:fldSimple w:instr="REF A"><w:r><w:t>1</w:t></w:r></w:fldSimple><m:oMath><m:r><m:t>A</m:t></m:r></m:oMath><w:del w:id="9" w:author=""><w:r><w:delText>old</w:delText></w:r></w:del></w:p>'
        make_doc(self.src,content); a=docx_text_compare.load(self.src)
        for old,new in [('REF A','REF B'),('<m:t>A','<m:t>B'),('>old<','>new<'),('w:author=""','w:author="other"')]:
            rebuild(self.src,self.dst,{'word/document.xml':(old,new)}); b=docx_text_compare.load(self.dst)
            self.assertNotEqual(a,b)
            if old=='>old<': self.assertEqual(a[('word/document.xml','accept')],b[('word/document.xml','accept')]); self.assertNotEqual(a[('word/document.xml','reject')],b[('word/document.xml','reject')])
        self.assertEqual(docx_text_compare.main(self.src,self.dst,self.log),1)
        with self.assertRaises(FileExistsError): docx_text_compare.main(self.src,self.dst,self.src)

    def test_all_story_content_and_links(self):
        for kind,rt in [('header','hdr'),('footer','ftr'),('footnotes','footnotes'),('endnotes','endnotes'),('comments','comments')]:
            p='<w:p><w:r><w:t>one</w:t></w:r></w:p>'; child={'comments':'comment','endnotes':'endnote','footnotes':'footnote'}.get(kind)
            if child: p=f'<w:{child} w:id="1">{p}</w:{child}>'
            b=self.root/'b.docx'; add_parts(self.src,b,[(kind+'.xml',wtype(kind),kind,f'<w:{rt} xmlns:w="{W}">{p}</w:{rt}>')]); rebuild(b,self.dst,{'word/'+kind+'.xml':('>one<','>two<')}); self.assertNotEqual(docx_text_compare.load(b),docx_text_compare.load(self.dst))
        rebuild(self.src,self.dst,{'word/document.xml':('Hello','Hello')},{'word/_rels/document.xml.rels':f'<Relationships xmlns="{PR}"><Relationship Id="rId1" Type="{R}/styles" Target="styles.xml"/><Relationship Id="extra" Type="{R}/hyperlink" TargetMode="External" Target="https://example.org/"/></Relationships>'}); self.assertNotEqual(docx_text_compare.load(self.src),docx_text_compare.load(self.dst))

    def test_core_props_and_publication(self):
        core='<a:coreProperties xmlns:a="'+core_props.CP+'" xmlns:t="'+core_props.DT+'"><a:revision>7</a:revision><t:created>2000-01-01T00:00:00Z</t:created><t:modified>2001-01-01T00:00:00Z</t:modified></a:coreProperties>'
        rel=f'<Relationship xmlns="{PR}" Id="rCore" Type="{PR}/metadata/core-properties" Target="docProps/core.xml"/>'
        b=self.root/'b.docx'; rebuild(self.src,b,{'_rels/.rels':('</Relationships>',rel+'</Relationships>')},{'docProps/core.xml':core}); before=b.read_bytes()
        for fn,args in [(core_props.touch,(b,b)),(core_props.fix,(b,b,b))]:
            with self.assertRaises(FileExistsError): fn(*args)
        core_props.touch(b,self.dst); self.assertEqual(b.read_bytes(),before); self.assertEqual(core_props.core(Docx(self.dst))[1][0].text,'8')
        c=self.root/'fixed.docx'; core_props.fix(b,self.dst,c); self.assertEqual(core_props.core(Docx(c))[1][1].text,'2000-01-01T00:00:00Z')
        with self.assertRaises(FileExistsError):
            with outputs([self.log,c.with_name('race.txt')]) as (x,y):
                x.write_text('x'); y.write_text('y'); c.with_name('race.txt').write_text('foreign')
        self.assertFalse(self.log.exists()); self.assertEqual(c.with_name('race.txt').read_text(),'foreign')

    def test_explicit_roles_language_fields_math_revisions_table_header(self):
        parts=['<w:p><w:r><w:t>example</w:t></w:r></w:p>']*8
        parts+=['<w:p><w:fldSimple w:instr="SEQ Figure"><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>', '<w:p><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></w:p>', '<w:p><w:ins w:id="7" w:author="editor"><w:r><w:t>new</w:t></w:r></w:ins><w:del w:id="9" w:author="editor"><w:r><w:delText>old</w:delText></w:r></w:del></w:p>', '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>']
        make_doc(self.src,''.join(parts),styles_extra='<w:rPr><w:i/><w:lang w:val="zh-CN"/></w:rPr>'); b=self.root/'b.docx'; add_parts(self.src,b,[('settings.xml',wtype('settings'),'settings',f'<w:settings xmlns:w="{W}"><w:trackRevisions/></w:settings>'),('header1.xml',wtype('header'),'header',f'<w:hdr xmlns:w="{W}"><w:p><w:r><w:t>head</w:t></w:r></w:p></w:hdr>')],{'word/document.xml':('<w:sectPr>',f'<w:sectPr><w:headerReference xmlns:r="{R}" w:type="default" r:id="ex1"/>')}); orig=b.read_bytes()
        roles=['title','doc_label','authors','affiliations','heading1','subheading','si_notes_heading','references','caption','inline_math','body','table']; self.roleset({'word/document.xml':roles,'word/header1.xml':['header']}); self.assertEqual(unify(b,self.dst,self.roles),13); self.assertEqual(b.read_bytes(),orig)
        a,o=Docx(b),Docx(self.dst); self.assertEqual(a.raw['word/settings.xml'],o.raw['word/settings.xml']); ps=list(o.stories[o.main].iter(q('p')))
        def prop(i,k,attr): return ps[i].find(q('pPr')+'/'+q(k)).get(q(attr))
        self.assertEqual(prop(0,'spacing','line'),'276'); self.assertEqual(prop(4,'outlineLvl','val'),'0'); self.assertEqual(prop(6,'pageBreakBefore','val'),'1'); self.assertEqual(prop(9,'spacing','lineRule'),'exact'); self.assertEqual(prop(11,'jc','val'),'center'); self.assertEqual(next(ps[9].iter('{%s}t'%M)).text,'x'); self.assertEqual(next(ps[8].iter(q('fldSimple'))).get(q('instr')),'SEQ Figure'); self.assertEqual(next(ps[10].iter(q('delText'))).text,'old')
        word_export_pdf.require_doc_language(o,'en-US'); self.assertIn(b'en-US',o.raw['word/footer_unify.xml']); self.assertNotIn(b'zh-CN',o.raw['word/styles.xml']); self.assertIsNotNone(o.trees['word/styles.xml'].find('.//'+q('i')))

    def test_numbering_toc_and_complex_ref_results_preserved(self):
        markup='<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="9"/></w:numPr></w:pPr><w:bookmarkStart w:id="3" w:name="target"/><w:r><w:t>List item</w:t></w:r><w:bookmarkEnd w:id="3"/></w:p><w:p><w:fldSimple w:instr="TOC"><w:r><w:t>List item</w:t></w:r></w:fldSimple></w:p><w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>REF tar</w:instrText></w:r><w:r><w:instrText>get</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
        make_doc(self.src,markup); b=self.root/'list.docx'; add_parts(self.src,b,[('numbering.xml',wtype('numbering'),'numbering',f'<w:numbering xmlns:w="{W}"><w:abstractNum w:abstractNumId="2"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="9"><w:abstractNumId w:val="2"/></w:num></w:numbering>')]); self.roleset(['list','toc','body']); unify(b,self.dst,self.roles); o=Docx(self.dst); ps=list(o.stories[o.main].iter(q('p'))); self.assertEqual([e.text for e in ps[2].iter(q('instrText'))],['REF tar','get']); result=next(ps[2].iter(q('t'))); self.assertEqual(result.getparent().find(q('rPr')+'/'+q('color')).get(q('val')),'1D72B2'); self.assertEqual(ps[0].find('.//'+q('numId')).get(q('val')),'9')

    def test_histories_and_textboxes_never_skipped_by_compare(self):
        make_doc(self.src,'<w:p><w:pPr><w:pPrChange w:id="4" w:author=""><w:pPr><w:jc w:val="center"/></w:pPr></w:pPrChange></w:pPr><w:r><w:pict><w:txbxContent><w:p><w:r><w:t>inside box</w:t></w:r></w:p></w:txbxContent></w:pict></w:r></w:p>'); a=docx_text_compare.load(self.src)
        for old,new in [('inside box','changed'),('val="center"','val="left"')]:
            rebuild(self.src,self.dst,{'word/document.xml':(old,new)}); self.assertNotEqual(a,docx_text_compare.load(self.dst))

    def test_plain_doi_preserves_punctuation_and_emphasis(self):
        make_doc(self.src,'<w:p><w:r><w:rPr><w:b/><w:i/></w:rPr><w:t>Reference: 10.1234/test(1).</w:t></w:r></w:p>'); self.roleset(['references']); unify(self.src,self.dst,self.roles)
        pkg=Docx(self.dst); root=pkg.stories[pkg.main]; link=next(root.iter(q('hyperlink'))); self.assertEqual(pkg.rels[pkg.main][link.get('{%s}id'%R)][2],'https://doi.org/10.1234/test(1)'); self.assertEqual(''.join(e.text for e in root.iter(q('t'))),'Reference: 10.1234/test(1).'); self.assertIsNotNone(link.find('.//'+q('i'))); self.assertEqual(link.find('.//'+q('u')).get(q('val')),'none'); self.assertEqual(link.find('.//'+q('rFonts')).get(q('ascii')),'Harding Text Semibold')

    def test_math_actual_font_and_delimiters(self):
        make_doc(self.src,'<w:p><m:oMath><m:d><m:dPr><m:begChr m:val="ˉ"/><m:sepChr m:val="|"/><m:endChr m:val=")"/></m:dPr><m:e><m:r><m:t>x</m:t></m:r></m:e></m:d></m:oMath></w:p>'); add_parts(self.src,self.dst,[('settings.xml',wtype('settings'),'settings',f'<w:settings xmlns:w="{W}" xmlns:m="{M}"><m:mathPr><m:mathFont m:val="Actual"/></m:mathPr></w:settings>')]); missing,review,n=math_glyph_check.audit(Docx(self.dst),'Profile',lambda family:set(map(ord,'x|)')) if family=='Actual' else set()); self.assertEqual(n,4); self.assertEqual(list(missing),[('word/document.xml','Actual',0x2c9)]); self.assertTrue(review)

    def picture_fixture(self):
        drawing=f'<w:drawing xmlns:a="{A}" xmlns:asvg="{ASVG}" xmlns:wp="{WP}" xmlns:r="{R}" xmlns:pic="{PIC}"><wp:inline><wp:extent cx="127000" cy="254000"/><wp:docPr id="1" name="Picture"/><a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="ex0"><a:extLst><a:ext><asvg:svgBlip r:embed="ex1"/></a:ext></a:extLst></a:blip></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>'
        make_doc(self.src,f'<w:p><w:r>{drawing}</w:r></w:p>'); buf=io.BytesIO(); Image.new('RGBA',(2,4)).save(buf,format='PNG'); svg=b'<svg xmlns="http://www.w3.org/2000/svg" width="10pt" height="20pt"/>'; b=self.root/'pair.docx'; add_parts(self.src,b,[('media/img.png','image/png','image',buf.getvalue()),('media/img.svg','image/svg+xml','image',svg)]); return b,svg

    def test_fallback_requires_one_drawing_one_blip_and_extent(self):
        b,svg=self.picture_fixture(); self.assertEqual(fallback.pair(b,10,20)[3],svg)
        source=svg.replace(b'width=',b'fill="red" width='); replacement=self.root/'originalbytes.docx'; restored=fallback.restore_source(b,replacement,source,10,20)
        self.assertEqual(restored[3],source); self.assertEqual(restored[2],fallback.pair(b)[2]); self.assertEqual(fallback.pair(replacement)[3],source)
        with self.assertRaises(ValueError): fallback.pair(b,20,10)
        rebuild(b,self.dst,{'word/document.xml':('<a:extLst>','</a:blip><a:blip><a:extLst>')})
        with self.assertRaises(ValueError): fallback.pair(self.dst)

    def test_insert_never_opens_manuscript_and_preserves_tracking(self):
        b,svg=self.picture_fixture(); make_doc(self.src,'<w:p><w:r><w:t>QQSVGFIG01QQ</w:t></w:r></w:p><w:p><w:ins w:author="editor" w:id="5"><w:r><w:t>new</w:t></w:r></w:ins></w:p>'); c=self.root/'manuscript.docx'; add_parts(self.src,c,[('settings.xml',wtype('settings'),'settings',f'<w:settings xmlns:w="{W}"><w:trackRevisions/></w:settings>')]); pic=self.root/'fig1.svg'; pic.write_bytes(svg); before=c.read_bytes()
        with patch.object(word_insert_svgs,'private_word',return_value=contextlib.nullcontext(None)),patch.object(word_insert_svgs,'generate',return_value=fallback.pair(b,10,20)) as g:
            word_insert_svgs.insert(c,self.root,self.dst,self.log,100); self.assertEqual(g.call_args.args[2],pic); self.assertNotIn(c,g.call_args.args); self.assertEqual(c.read_bytes(),before)
        o=Docx(self.dst); self.assertEqual(o.raw['word/settings.xml'],Docx(c).raw['word/settings.xml']); self.assertIn(b'<w:ins',o.raw[o.main]); self.assertNotIn(b'QQSVG',o.raw[o.main]); self.assertEqual(fallback.pair(self.dst,10,20)[3],svg)
        (self.root/'1-other.svg').write_bytes(svg)
        with self.assertRaises(ValueError): word_insert_svgs.inputs(self.root,'QQSVGFIG{n:02d}QQ')
        with self.assertRaises(ValueError): word_insert_svgs.insert(c,self.root,self.log,self.log,100)

    def test_owner_guard_errors_and_ownership(self):
        with patch.object(word_com_guard.subprocess,'run',side_effect=subprocess.CalledProcessError(1,'tasklist')):
            with self.assertRaises(subprocess.CalledProcessError): word_com_guard.word_pids()
        with patch.object(word_com_guard,'word_pids',return_value={4}), patch.object(word_com_guard.subprocess,'Popen') as start:
            with self.assertRaises(ValueError):
                with word_com_guard.private_word(self.root): pass
            start.assert_not_called()
        proc=Mock(pid=10);proc.poll.return_value=None; app=Mock(); app.Documents.Count=1; app.ActiveDocument.FullName=str(self.src)
        with patch.object(word_com_guard,'window_pid',return_value=11):
            with self.assertRaises(ValueError): word_com_guard.verify_owner(proc,app,self.src)
        with patch.object(word_com_guard,'window_pid',return_value=10): word_com_guard.verify_owner(proc,app,self.src)

    def test_incremental_pdf_language_change_only(self):
        import pymupdf as fitz
        self.roleset(['body','caption']); unify(self.src,self.dst,self.roles); raw=self.root/'raw.pdf'; changed=self.root/'changed.pdf'
        with fitz.open() as d:
            p=d.new_page(); p.insert_text((72,72),'English content'); d.set_toc([[1,'Title',1]]); d.embfile_add('data.bin',b'payload'); d.xref_set_key(d.pdf_catalog(),'Lang','(zh)'); d.save(raw)
        # Independent writer simulates Word: attached MathML must NOT force /UseAttachments.
        import pikepdf
        alt=self.root/'wordlike.pdf'
        with pikepdf.open(raw) as p:
            p.Root.PageMode=pikepdf.Name.UseOutlines; p.save(alt)
        raw=alt
        original=raw.read_bytes(); word_export_pdf.repair_catalog(raw,changed,Docx(self.dst),'en-US'); self.assertTrue(changed.read_bytes().startswith(original)); self.assertEqual(raw.read_bytes(),original)
        with fitz.open(changed) as d: self.assertEqual(d.embfile_get('data.bin'),b'payload'); self.assertEqual(d.get_toc()[0][1],'Title'); self.assertEqual(d.xref_get_key(d.pdf_catalog(),'Lang')[1],'en-US')
        with self.assertRaises(ValueError): word_export_pdf.repair_catalog(raw,self.root/'bad.pdf',Docx(self.src),'en-US')

if __name__=='__main__': unittest.main()
