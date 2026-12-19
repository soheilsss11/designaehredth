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


if __name__ == '__main__':
    unittest.main()
