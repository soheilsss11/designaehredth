import unittest
from pathlib import Path
from zipfile import ZipFile
from lxml import etree

ROOT=Path(__file__).resolve().parents[1]
NS={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
class NextPagesTests(unittest.TestCase):
    def test_approved_pages_unchanged_and_index(self):
        with ZipFile(ROOT/'pasargad-pages-1-3-v14.docx') as a, ZipFile(ROOT/'pasargad-pages-1-6.docx') as b:
            pa=etree.fromstring(a.read('word/document.xml')).xpath('//w:body/w:p',namespaces=NS)
            pb=etree.fromstring(b.read('word/document.xml')).xpath('//w:body/w:p',namespaces=NS)
            self.assertEqual(len(pb),6)
            for x,y in zip(pa,pb[:3]):
                self.assertEqual(etree.tostring(x,method='c14n',exclusive=True),etree.tostring(y,method='c14n',exclusive=True))
            labels=['مروری کلان','بررسی وضعیت فعلی','راه‌حل چیست؟','مدل پیشنهادی همکاری و نحوه همراهی']
            for i,label in enumerate(labels):
                self.assertEqual(''.join(pb[4].xpath('.//*[@id="t%d"]//w:t/text()'%(1710+i),namespaces=NS)),label)
            self.assertEqual(''.join(pb[5].xpath('.//*[@id="t1717"]//w:t/text()',namespaces=NS)),'مروری کلان')
            for name in b.namelist():
                if name.endswith('.rels'):
                    self.assertFalse([r for r in etree.fromstring(b.read(name)) if r.get('TargetMode')=='External'])
if __name__=='__main__':unittest.main()
