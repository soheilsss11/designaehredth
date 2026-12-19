import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile
from lxml import etree

ROOT = Path(__file__).resolve().parents[1]


class ReferenceEndingTest(unittest.TestCase):
    def test_three_pages_and_editable_content(self):
        with tempfile.TemporaryDirectory() as directory:
            output = Path(directory) / 'ending.docx'
            subprocess.run([sys.executable, str(ROOT / 'tools/build_pasargad_reference_end_pages.py'), str(output)], check=True)
            with ZipFile(output) as package:
                tree = etree.fromstring(package.read('word/document.xml'))
                ns = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main', 'v': 'urn:schemas-microsoft-com:vml'}
                self.assertEqual(len(tree.xpath('//w:pageBreakBefore[not(@w:val) or @w:val="1"]', namespaces=ns)), 2)
                content = ''.join(tree.xpath('//w:t/text()', namespaces=ns))
                for text in ('تهیه‌شده با احترام', 'آژانس روابط عمومی آرون', 'arounidea.com', 'ما انتخاب نهایی شما هستیم', 'we are your final choice', 'info@arounidea.com'):
                    self.assertIn(text, content)
                self.assertGreaterEqual(len(tree.xpath('//v:imagedata', namespaces=ns)), 6)
                self.assertGreaterEqual(len(tree.xpath('//v:oval', namespaces=ns)), 4)
                boxes = tree.xpath('//v:shape[.//w:t[text()="ما انتخاب نهایی شما هستیم" or text()="we are your final choice"]]', namespaces=ns)
                self.assertEqual(len(boxes), 2)
                for box in boxes:
                    self.assertIn('margin-left:150pt', box.get('style'))
                    self.assertIn('width:295pt', box.get('style'))

    def test_customer_logo_and_original_table_survive_replacement(self):
        sys.path.insert(0, str(ROOT / 'tools'))
        from build_pasargad_reference_end_pages import replace_closing
        from docx import Document
        doc=Document(ROOT / 'pasargad-proposal-lines-ending-corrected.docx')
        expected=doc.tables[0].cell(0,0).text
        replace_closing(doc, ROOT / 'assets/mellat-mark.png')
        self.assertEqual(doc.tables[0].cell(0,0).text, expected)
        self.assertIn('we are your final choice', ''.join(doc.element.body.xpath('.//w:t/text()')))
        import io
        from PIL import Image
        pics=doc.element.body.xpath('./w:p')[-3].xpath('.//*[local-name()="imagedata"]')
        bank=doc.part.related_parts[pics[-1].get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')]
        with Image.open(io.BytesIO(bank.blob)) as logo:
            self.assertGreater(logo.width, 100)  # embedded supplied logo, not a page screenshot


if __name__ == '__main__':
    unittest.main()
