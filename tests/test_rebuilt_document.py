import unittest
from pathlib import Path
from zipfile import ZipFile
from lxml import etree

DOCUMENT = Path('reference-rebuilt-226-pages-v6.docx')
NS = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main', 'v': 'urn:schemas-microsoft-com:vml'}

@unittest.skipUnless(DOCUMENT.exists(), 'Rebuilt Word file is not present')
class RebuiltDocumentTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        with ZipFile(DOCUMENT) as doc:
            assert doc.testzip() is None
            cls.xml = etree.fromstring(doc.read('word/document.xml'))
        cls.pages = cls.xml.xpath('//w:body/w:p', namespaces=NS)

    def test_page_count_and_numbered_circles(self):
        self.assertEqual(len(self.pages), 226)
        circles = self.xml.xpath('//v:oval[starts-with(@id,"numbered")]', namespaces=NS)
        self.assertEqual(len(circles), 232)
        self.assertTrue(all(c.xpath('.//w:jc[@w:val="center"]', namespaces=NS) for c in circles))

    def test_example_body_is_one_rtl_justified_box(self):
        shapes = self.pages[6].xpath('.//v:shape[v:textbox]', namespaces=NS)
        first = next(s for s in shapes if 'برند شخصی دکتر حامد' in s.xpath('string(.//w:t)', namespaces=NS))
        text = first.xpath('string(.//w:t)', namespaces=NS)
        self.assertIn('قابل استفاده باشد', text)
        self.assertTrue(first.xpath('.//w:jc[@w:val="both"]', namespaces=NS))
        self.assertTrue(first.xpath('.//w:pPr/w:bidi', namespaces=NS))
        self.assertEqual(first.xpath('string(.//w:spacing/@w:line)', namespaces=NS), '280')
        self.assertEqual(first.xpath('string(.//w:rFonts/@w:cs)', namespaces=NS), 'Vazirmatn')

    def test_filled_shapes_contain_centered_editable_text(self):
        shapes = self.xml.xpath('//v:shape[v:fill and v:textbox]', namespaces=NS)
        self.assertGreater(len(shapes), 700)
        self.assertTrue(all('v-text-anchor:middle' in s.get('style') and
                            s.xpath('.//w:jc[@w:val="center"]', namespaces=NS)
                            for s in shapes))
        table_cells = self.pages[10].xpath('.//v:shape[v:fill and v:textbox]', namespaces=NS)
        texts = [s.xpath('string(.//w:t)', namespaces=NS) for s in table_cells]
        self.assertTrue(any('تشخیص نقش کنونی' in t and 'درخواست های مرتبط تر' in t for t in texts))

    def test_page_two_retains_low_opacity_pattern(self):
        self.assertEqual(len(self.pages[1].xpath('.//v:fill[@opacity="0.0300"]', namespaces=NS)), 1658)

if __name__ == '__main__':
    unittest.main()
