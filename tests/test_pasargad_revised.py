"""Checks for compact Pasargad layout and its unchanged source text."""
import unittest
from pathlib import Path
from zipfile import ZipFile
from lxml import etree
from PIL import Image

ROOT = Path(__file__).resolve().parents[1]
DOC = ROOT / 'proposal-pasargad-dotone-revised.docx'
SOURCE = ROOT / '.cache/proposals/Aron-F161-پاسارگاد-پروپوزال.docx'
NS = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
      'v': 'urn:schemas-microsoft-com:vml'}


class CompactProposalTests(unittest.TestCase):
    def test_cover_logo_transparent_and_separate(self):
        image = Image.open(ROOT / 'assets/pasargad-mark-transparent.png').convert('RGBA')
        self.assertEqual(image.getpixel((0, 0))[3], 0)
        with ZipFile(DOC) as out:
            self.assertIsNone(out.testzip())
            root = etree.fromstring(out.read('word/document.xml'))
            self.assertGreaterEqual(len(root.xpath('//v:imagedata', namespaces=NS)), 3)
            self.assertEqual(len(root.xpath('//w:footnoteReference', namespaces=NS)), 1)
            self.assertEqual(len([x for x in out.namelist() if x.startswith('word/media/')]), 3)

    @unittest.skipUnless(SOURCE.exists(), 'Source document is unavailable')
    def test_complete_source_and_footnote_are_preserved(self):
        with ZipFile(SOURCE) as src, ZipFile(DOC) as out:
            def texts(archive, part):
                return etree.fromstring(archive.read(part)).xpath('//w:t/text()', namespaces=NS)
            actual = iter(texts(out, 'word/document.xml'))
            for item in texts(src, 'word/document.xml'):
                self.assertTrue(any(item == candidate for candidate in actual), repr(item))
            self.assertEqual(texts(src, 'word/footnotes.xml'), texts(out, 'word/footnotes.xml'))


if __name__ == '__main__':
    unittest.main()
