"""Synthetic tests for the house font audit. No installation or Office access."""
import tempfile
from pathlib import Path
import unittest
import pymupdf
from audit_pdf_text import audit_pdf, _fallback_status


class Tests(unittest.TestCase):
    def test_classification(self):
        covered={ord('A')}; self.assertEqual(_fallback_status({(0x2603,2)},True,covered),'allowed-fallback')
        self.assertEqual(_fallback_status({(65,1)},True,covered),'fail'); self.assertEqual(_fallback_status({(0x2603,0)},True,covered),'fail')
        self.assertEqual(_fallback_status(set(),True,covered),'review'); self.assertEqual(_fallback_status({(0x2603,2)},True,None),'review')
    def test_live_font_and_embedded_fallback(self):
        from house_layout import GRAPHIK_DIR
        import matplotlib
        from matplotlib.font_manager import findfont, FontProperties
        from fontTools.ttLib import TTFont
        other=Path(findfont(FontProperties(family='DejaVu Sans')))
        def page(path,text):
            with pymupdf.open() as doc:
                p=doc.new_page(); p.insert_font(fontname='Fixture',fontfile=str(path)); p.insert_text((72,72),text,fontname='Fixture',fontsize=8)
                return audit_pdf(doc.tobytes())
        self.assertEqual(page(GRAPHIK_DIR/'Graphik-Regular.ttf','A')['verdict'],'PASS')
        self.assertEqual(page(other,'A')['verdict'],'FAIL')
        self.assertEqual(page(other,'☃')['verdict'],'PASS')

if __name__=='__main__': unittest.main()
