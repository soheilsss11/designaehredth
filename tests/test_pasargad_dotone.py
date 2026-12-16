"""Structural regression checks for the Pasargad reference-layout draft."""
import unittest
from pathlib import Path
from zipfile import ZipFile
from lxml import etree

ROOT = Path(__file__).resolve().parents[1]
DOC = ROOT / 'proposal-pasargad-dotone.docx'
SOURCE = ROOT / '.cache/proposals/Aron-F161-پاسارگاد-پروپوزال.docx'
NS = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
      'v': 'urn:schemas-microsoft-com:vml'}


class PasargadDotoneTests(unittest.TestCase):
    @unittest.skipUnless(SOURCE.exists(), 'Source document not available locally')
    def test_original_body_and_footnote_preserved(self):
        with ZipFile(SOURCE) as src, ZipFile(DOC) as out:
            def texts(archive, part):
                return etree.fromstring(archive.read(part)).xpath('//w:t/text()', namespaces=NS)
            original = texts(src, 'word/document.xml')
            result = iter(texts(out, 'word/document.xml'))
            for text in original:
                self.assertTrue(any(text == candidate for candidate in result), repr(text))
            self.assertEqual(texts(src, 'word/footnotes.xml'), texts(out, 'word/footnotes.xml'))

    def test_editable_elements_and_footnote(self):
        with ZipFile(DOC) as archive:
            self.assertIsNone(archive.testzip())
            root = etree.fromstring(archive.read('word/document.xml'))
            self.assertEqual(len(root.xpath('//w:footnoteReference', namespaces=NS)), 1)
            self.assertGreater(len(root.xpath('//v:oval|//v:rect|//v:roundrect', namespaces=NS)), 120)
            self.assertEqual(len([n for n in archive.namelist() if n.startswith('word/media/')]), 3)
            text = ' '.join(root.xpath('//w:t/text()', namespaces=NS))
            self.assertIn('آژانس روابط عمومی آرون و بانک پاسارگاد', text)
            self.assertNotIn('دات وان', text)
            self.assertIn('مسیر پیش رو', text)


if __name__ == '__main__':
    unittest.main()
