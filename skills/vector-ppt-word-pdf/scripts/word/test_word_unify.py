"""Synthetic, Word-free tests for word_unify's supported and refused subset."""
import json
import tempfile
import unittest
import zipfile
from pathlib import Path

from lxml import etree
from word_unify import Refusal, unify
from wordcommon import W, q

HERE = Path(__file__).resolve().parent
CT = 'http://schemas.openxmlformats.org/package/2006/content-types'
PR = 'http://schemas.openxmlformats.org/package/2006/relationships'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'


def make_doc(path, content=None, extra=None, styles_extra='', settings=None):
    if content is None:
        content = ('<w:p><w:bookmarkStart w:id="4" w:name="anchor"/><w:r><w:rPr><w:i/>'
                   '<w:vertAlign w:val="superscript"/></w:rPr><w:t>Hello</w:t></w:r>'
                   '<w:bookmarkEnd w:id="4"/></w:p><w:p><w:r><w:t>Caption</w:t></w:r></w:p>')
    document = (f'<w:document xmlns:w="{W}" xmlns:m="{M}"><w:body>{content}'
                '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>')
    styles = (f'<w:styles xmlns:w="{W}"><w:style w:type="paragraph" w:default="1" '
              f'w:styleId="Normal"><w:name w:val="Normal"/>{styles_extra}</w:style></w:styles>')
    ct = (f'<Types xmlns="{CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
          '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>')
    rootrels = (f'<Relationships xmlns="{PR}"><Relationship Id="rId1" Type="{R}/officeDocument" '
                'Target="word/document.xml"/></Relationships>')
    docrels = (f'<Relationships xmlns="{PR}"><Relationship Id="rId1" Type="{R}/styles" '
               'Target="styles.xml"/></Relationships>')
    with zipfile.ZipFile(path, 'w', compression=zipfile.ZIP_DEFLATED) as z:
        for name, value in {'[Content_Types].xml': ct, '_rels/.rels': rootrels, 'word/document.xml': document,
                            'word/styles.xml': styles, 'word/_rels/document.xml.rels': docrels}.items():
            z.writestr(name, value)
        if settings is not None:
            z.writestr('word/settings.xml', f'<w:settings xmlns:w="{W}">{settings}</w:settings>')
        for name, data in (extra or {}).items():
            z.writestr(name, data)


class Tests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory(prefix='.word-unify-tests-')
        self.root = Path(self.tmp.name)
        self.src = self.root / 'in.docx'
        self.dst = self.root / 'out.docx'
        self.roles = self.root / 'roles.json'
        self.roles.write_text(json.dumps(['body', 'caption']), encoding='utf-8')
        make_doc(self.src)

    def tearDown(self):
        self.tmp.cleanup()

    def test_simple_and_bookmark_preserved(self):
        before = self.src.read_bytes()
        self.assertEqual(unify(self.src, self.dst, self.roles), 2)
        self.assertEqual(self.src.read_bytes(), before)
        with zipfile.ZipFile(self.dst) as z:
            self.assertIsNone(z.testzip())
            doc = etree.fromstring(z.read('word/document.xml'))
            p = doc.find(f'{q("body")}/{q("p")}')
            self.assertEqual(p.find(q('bookmarkStart')).get(q('name')), 'anchor')
            self.assertEqual(p.find(q('bookmarkEnd')).get(q('id')), '4')
            self.assertEqual(p.find(f'{q("r")}/{q("t")}').text, 'Hello')
            self.assertIsNotNone(p.find(f'{q("r")}/{q("rPr")}/{q("i")}'))
            self.assertEqual(p.find(f'{q("r")}/{q("rPr")}/{q("vertAlign")}').get(q('val')), 'superscript')
            self.assertEqual(p.find(f'{q("pPr")}/{q("spacing")}').get(q('line')), '424')
            ps = doc.find(q('body')).findall(q('p'))
            self.assertEqual(ps[1].find(f'{q("r")}/{q("rPr")}/{q("color")}').get(q('val')), '1D72B2')
            self.assertEqual(ps[1].find(f'{q("r")}/{q("rPr")}/{q("sz")}').get(q('val')), '18')
            sect = doc.find(f'{q("body")}/{q("sectPr")}')
            self.assertEqual(sect.find(q('lnNumType')).get(q('countBy')), '5')
            self.assertEqual(sect.find(q('pgSz')).get(q('w')), '12240')
            self.assertIn('word/footer_unify.xml', z.namelist())

    def test_existing_output_and_input_are_never_overwritten(self):
        self.dst.write_bytes(b'important')
        with self.assertRaises(Refusal):
            unify(self.src, self.dst, self.roles)
        self.assertEqual(self.dst.read_bytes(), b'important')
        original = self.src.read_bytes()
        with self.assertRaises(Refusal):
            unify(self.src, self.src, self.roles)
        self.assertEqual(self.src.read_bytes(), original)

    def test_protected_or_ambiguous_content_refused(self):
        examples = {
            'math': '<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>',
            'unknown_field': '<w:fldSimple w:instr="UNSUPPORTED"><w:r><w:t>1</w:t></w:r></w:fldSimple>',
            'complex_field': '<w:r><w:fldChar w:fldCharType="begin"/></w:r>',
            'content_control': '<w:sdt><w:sdtContent><w:r><w:t>x</w:t></w:r></w:sdtContent></w:sdt>',
            'comment': '<w:commentRangeStart w:id="0"/>',
            'textbox': '<w:r><w:pict/></w:r>',
        }
        for name, content in examples.items():
            with self.subTest(name=name):
                make_doc(self.src, f'<w:p>{content}</w:p>')
                self.roles.write_text('["body"]', encoding='utf-8')
                source = self.src.read_bytes()
                with self.assertRaises(Refusal):
                    unify(self.src, self.dst, self.roles)
                self.assertFalse(self.dst.exists())
                self.assertEqual(self.src.read_bytes(), source)

    def test_ambiguous_format_and_role_refused(self):
        make_doc(self.src, styles_extra='<w:rPr><w:rFonts w:ascii="Wingdings"/></w:rPr>')
        with self.assertRaises(Refusal):
            unify(self.src, self.dst, self.roles)
        self.assertFalse(self.dst.exists())
        make_doc(self.src)
        self.roles.write_text('["body"]', encoding='utf-8')
        with self.assertRaises(Refusal):
            unify(self.src, self.dst, self.roles)

    def test_orphan_footer_and_unrelated_settings_refused(self):
        make_doc(self.src, extra={'word/footer1.xml': '<f/>'})
        with self.assertRaises(Refusal):
            unify(self.src, self.dst, self.roles)
        make_doc(self.src, settings='<w:trackRevisions/>')
        with self.assertRaises(Refusal):
            unify(self.src, self.dst, self.roles)
        self.assertFalse(self.dst.exists())

    def test_duplicate_zip_entries_refused(self):
        with zipfile.ZipFile(self.src, 'a') as z:
            z.writestr('word/document.xml', '<bad/>')
        with self.assertRaises(Refusal):
            unify(self.src, self.dst, self.roles)
        self.assertFalse(self.dst.exists())


if __name__ == '__main__':
    unittest.main()
