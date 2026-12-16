"""Structural comparisons of the first pages; these do not certify rendering."""
import unittest
from pathlib import Path
from zipfile import ZipFile
from lxml import etree

ROOT = Path(__file__).resolve().parents[1]
NS = {'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}

class FirstThreePages(unittest.TestCase):
    def test_reused_page_artwork(self):
        with ZipFile(ROOT/'reference-rebuilt-ai-300-pages-v14.docx') as a, ZipFile(ROOT/'pasargad-pages-1-3-v14.docx') as b:
            source=etree.fromstring(a.read('word/document.xml')).xpath('//w:body/w:p',namespaces=NS)
            result=etree.fromstring(b.read('word/document.xml')).xpath('//w:body/w:p',namespaces=NS)
            self.assertEqual(len(result),3)
            for page in (1,2):
                aa=source[page].xpath('.//*[@id]'); bb=result[page].xpath('.//*[@id]')
                self.assertEqual([x.get('id') for x in aa],[x.get('id') for x in bb])
                for x,y in zip(aa,bb):
                    if x.get('id')=='t1671':continue
                    self.assertEqual(etree.tostring(x,method='c14n',exclusive=True),etree.tostring(y,method='c14n',exclusive=True),x.get('id'))
            self.assertIn('آرون  ·  همراه تخصصی روابط عمومی و ساخت اعتبار برند  |  آبان ۱۴۰۵',''.join(result[1].xpath('.//w:t/text()',namespaces=NS)))
            for name in b.namelist():
                if name.endswith('.rels'):
                    rels=etree.fromstring(b.read(name))
                    self.assertFalse([r for r in rels if r.get('TargetMode')=='External'])

if __name__=='__main__':unittest.main()
