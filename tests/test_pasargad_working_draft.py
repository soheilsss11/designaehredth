"""Structural checks for the working proposal; not visual certification."""
import unittest
from pathlib import Path
from zipfile import ZipFile
from lxml import etree

ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / '.cache/proposals/Aron-F161-پاسارگاد-پروپوزال.docx'
OUTPUT = ROOT / 'proposal-pasargad-working-draft.docx'
NS = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}

@unittest.skipUnless(SOURCE.exists() and OUTPUT.exists(), 'source or working draft not available')
class WorkingDraftTest(unittest.TestCase):
    def test_source_paragraphs_and_footnote(self):
        with ZipFile(SOURCE) as a, ZipFile(OUTPUT) as b:
            self.assertIsNone(b.testzip())
            ar = etree.fromstring(a.read('word/document.xml'))
            br = etree.fromstring(b.read('word/document.xml'))
            def texts(root):
                return [''.join(p.xpath('.//w:t/text()', namespaces=NS))
                        for p in root.xpath('//w:body//w:p', namespaces=NS)]
            original = [t for t in texts(ar) if t.strip()]
            new = iter(texts(br))
            for text in original:
                self.assertTrue(any(candidate == text for candidate in new), text)
            self.assertEqual(a.read('word/footnotes.xml'), b.read('word/footnotes.xml'))
            self.assertEqual(len(br.xpath('//w:footnoteReference',namespaces=NS)),1)

    def test_approved_cover_frame(self):
        with ZipFile(ROOT/'cover-pasargad-transparent-v2.docx') as a, ZipFile(OUTPUT) as b:
            x=etree.fromstring(a.read('word/document.xml'))
            y=etree.fromstring(b.read('word/document.xml'))
            for sid in ('s1','s2','s3','s4','s5'):
                self.assertEqual(etree.tostring(x.xpath(f'//*[@id="{sid}"]')[0],method='c14n',exclusive=True),
                                 etree.tostring(y.xpath(f'//*[@id="{sid}"]')[0],method='c14n',exclusive=True))

if __name__ == '__main__':
    unittest.main()
