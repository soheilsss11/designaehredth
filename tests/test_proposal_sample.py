"""Checks for the sample proposal and its retained source content."""
import unittest
from pathlib import Path
from zipfile import ZipFile
from lxml import etree

ROOT = Path(__file__).resolve().parents[1]
OUTPUT = ROOT / 'proposal-pasargad-formatted.docx'
SOURCE = ROOT / '.cache/proposals/Aron-F161-پاسارگاد-پروپوزال.docx'
NS = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
      'v': 'urn:schemas-microsoft-com:vml'}


class ProposalSampleTests(unittest.TestCase):
    def test_editable_photo_free_cover(self):
        with ZipFile(OUTPUT) as archive:
            self.assertIsNone(archive.testzip())
            root = etree.fromstring(archive.read('word/document.xml'))
            self.assertEqual(len(root.xpath('//*[@id and starts-with(@id,"proposalCover")]', namespaces=NS)), 8)
            self.assertFalse([p for p in archive.namelist() if p.startswith('word/media/')])
            self.assertEqual(len(root.xpath('//w:footnoteReference', namespaces=NS)), 1)

    @unittest.skipUnless(SOURCE.exists(), 'Original source is not available in the local cache')
    def test_body_and_footnote_text_match_source(self):
        with ZipFile(SOURCE) as source, ZipFile(OUTPUT) as output:
            for part in ('word/document.xml', 'word/footnotes.xml'):
                with self.subTest(part=part):
                    src = etree.fromstring(source.read(part)).xpath('//w:t/text()', namespaces=NS)
                    dst = etree.fromstring(output.read(part)).xpath('//w:t/text()', namespaces=NS)
                    self.assertEqual(src, dst)


if __name__ == '__main__':
    unittest.main()
