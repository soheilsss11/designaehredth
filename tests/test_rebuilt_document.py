import unittest
from pathlib import Path
from zipfile import ZipFile
from lxml import etree

DOCUMENT = Path('reference-rebuilt-226-pages-v12.docx')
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
        self.assertEqual(first.xpath('string(.//w:rFonts/@w:cs)', namespaces=NS), 'IRANYekan')

    def test_filled_shapes_contain_centered_editable_text(self):
        shapes = self.xml.xpath('//v:shape[v:fill and v:textbox]', namespaces=NS)
        self.assertGreater(len(shapes), 700)
        self.assertTrue(all('v-text-anchor:middle' in s.get('style') and
                            s.xpath('.//w:jc[@w:val="center"]', namespaces=NS)
                            for s in shapes))
        table_cells = self.pages[10].xpath('.//v:shape[v:fill and v:textbox]', namespaces=NS)
        texts = [s.xpath('string(.//w:t)', namespaces=NS) for s in table_cells]
        self.assertTrue(any('تشخیص نقش کنونی' in t and 'درخواست های مرتبط تر' in t for t in texts))

    def test_page_five_rows_share_a_fixed_grid(self):
        import re
        shapes = self.pages[4].xpath('.//v:shape[v:textbox and not(v:fill)]', namespaces=NS)
        rows = [s for s in shapes if 'margin-left:88.48pt' in s.get('style', '')]
        self.assertEqual(len(rows), 11)
        positions = []
        for row in rows:
            style = row.get('style')
            self.assertIn('width:340.00pt;height:20.00pt', style)
            self.assertIn('mso-fit-shape-to-text:f', row.xpath('string(.//v:textbox/@style)', namespaces=NS))
            self.assertIn('direction:rtl', row.xpath('string(.//v:textbox/@style)', namespaces=NS))
            self.assertTrue(row.xpath('.//w:pPr/w:bidi', namespaces=NS))
            self.assertTrue(row.xpath('.//w:rPr/w:rtl', namespaces=NS))
            # With w:bidi, Word's logical left means the physical right edge.
            self.assertEqual(row.xpath('string(.//w:jc/@w:val)', namespaces=NS), 'left')
            positions.append(float(re.search(r'margin-top:([0-9.]+)pt', style).group(1)))
        self.assertTrue(all(abs((b-a)-24.996)<.02 for a,b in zip(positions,positions[1:])))

    def test_section_number_order_and_separator(self):
        for page,expected in ((9,'۱.۱. چه اتفاقی باید بیفتد؟'),(11,'۲.۱.'),(45,'۱۴.۱.'),(54,'۴.۲.')):
            texts = self.pages[page].xpath('.//w:txbxContent//w:t/text()', namespaces=NS)
            self.assertTrue(any(text.startswith(expected) for text in texts), (page+1, texts))

    def test_persian_quotes_are_balanced_and_logical(self):
        texts = self.xml.xpath('//w:txbxContent//w:t/text()', namespaces=NS)
        quoted = [text for text in texts if '«' in text or '»' in text]
        self.assertGreaterEqual(len(quoted), 35)
        for text in quoted:
            depth = 0
            for char in text:
                if char == '«': depth += 1
                elif char == '»':
                    depth -= 1
                    self.assertGreaterEqual(depth, 0, text)
            self.assertEqual(depth, 0, text)
        page13 = self.pages[12].xpath('.//w:txbxContent//w:t/text()', namespaces=NS)
        self.assertIn('«توسعه فرصت های سرمایه گذاری و کسب وکار در هوش مصنوعی با نگاه سازمانی.»', page13)
        page93 = self.pages[92].xpath('.//w:txbxContent//w:t/text()', namespaces=NS)
        self.assertTrue(any('نمونه «۸۸ به ۱»، تعریف شاخص ها' in t for t in page93))

    def test_page_two_retains_low_opacity_pattern(self):
        self.assertEqual(len(self.pages[1].xpath('.//v:fill[@opacity="0.0300"]', namespaces=NS)), 1658)

if __name__ == '__main__':
    unittest.main()
