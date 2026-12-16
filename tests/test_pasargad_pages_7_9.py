import unittest
from pathlib import Path
from zipfile import ZipFile
from lxml import etree

ROOT=Path(__file__).resolve().parents[1]
SOURCE=ROOT/'.cache/proposals/Aron-F161-پاسارگاد-پروپوزال.docx'
NS={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}

class PagesSevenToNine(unittest.TestCase):
    def test_approved_six_pages_unchanged(self):
        with ZipFile(ROOT/'pasargad-pages-1-6.docx') as a, ZipFile(ROOT/'pasargad-pages-1-9.docx') as b:
            before=etree.fromstring(a.read('word/document.xml')).xpath('//w:body/w:p',namespaces=NS)
            after=etree.fromstring(b.read('word/document.xml')).xpath('//w:body/w:p',namespaces=NS)
            for x,y in zip(before,after[:6]):
                self.assertEqual(etree.tostring(x,method='c14n',exclusive=True),etree.tostring(y,method='c14n',exclusive=True))
    @unittest.skipUnless(SOURCE.exists(),'source missing')
    def test_source_paragraphs_and_note(self):
        with ZipFile(SOURCE) as a,ZipFile(ROOT/'pasargad-pages-1-9.docx') as b:
            x=etree.fromstring(a.read('word/document.xml'));y=etree.fromstring(b.read('word/document.xml'))
            src=x.xpath('//w:body/w:p',namespaces=NS)
            actual=[''.join(p.xpath('.//w:t/text()',namespaces=NS)) for p in y.xpath('//w:body//w:p',namespaces=NS)]
            for i in range(3,12):
                expected=''.join(src[i].xpath('.//w:t/text()',namespaces=NS))
                self.assertIn(expected,actual,f'paragraph {i}')
            self.assertEqual(len(y.xpath('//w:footnoteReference',namespaces=NS)),1)
            fn_a=etree.fromstring(a.read('word/footnotes.xml'));fn_b=etree.fromstring(b.read('word/footnotes.xml'))
            self.assertEqual(fn_a.xpath('//w:footnote//w:t/text()',namespaces=NS),fn_b.xpath('//w:footnote//w:t/text()',namespaces=NS))
if __name__=='__main__':unittest.main()
