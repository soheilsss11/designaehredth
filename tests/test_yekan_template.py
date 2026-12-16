import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile
from lxml import etree

ROOT=Path(__file__).resolve().parents[1]
SOURCE=ROOT/'.cache/proposals/Aron-F161-پاسارگاد-پروپوزال.docx'
OUTPUT=ROOT/'pasargad-pages-1-11-yekan.docx'
NS={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main','v':'urn:schemas-microsoft-com:vml'}

class YekanTemplateTest(unittest.TestCase):
    def test_fonts_and_centering_and_no_external_images(self):
        with ZipFile(OUTPUT) as z:
            self.assertIsNone(z.testzip())
            r=etree.fromstring(z.read('word/document.xml'))
            fonts=r.xpath('//w:rFonts',namespaces=NS)
            self.assertTrue(fonts)
            for f in fonts:
                self.assertEqual(f.get('{%s}cs'%NS['w']),'Yekan Bakh')
            ovals=r.xpath('//v:oval[v:textbox]',namespaces=NS)
            badges=[o for o in ovals if ''.join(o.xpath('.//w:t/text()',namespaces=NS)).isdigit()]
            self.assertGreaterEqual(len(badges),4)
            for o in badges:
                self.assertIn('v-text-anchor:middle',o.get('style'))
                self.assertEqual(o.xpath('string(.//w:jc/@w:val)',namespaces=NS),'center')
            for name in z.namelist():
                if name.endswith('.rels'):
                    self.assertFalse([e for e in etree.fromstring(z.read(name)) if e.get('TargetMode')=='External'])
    @unittest.skipUnless(SOURCE.exists(),'source not available')
    def test_source_content_through_page_eleven(self):
        with ZipFile(SOURCE) as a, ZipFile(OUTPUT) as b:
            ar=etree.fromstring(a.read('word/document.xml'));br=etree.fromstring(b.read('word/document.xml'))
            src=ar.xpath('//w:body/w:p',namespaces=NS)
            dst=[''.join(p.xpath('.//w:t/text()',namespaces=NS)) for p in br.xpath('//w:body//w:p',namespaces=NS)]
            for i in list(range(0,2))+list(range(3,15)):
                self.assertIn(''.join(src[i].xpath('.//w:t/text()',namespaces=NS)),dst,f'source paragraph {i}')
            self.assertEqual(len(br.xpath('//w:footnoteReference',namespaces=NS)),1)
            self.assertEqual(etree.fromstring(a.read('word/footnotes.xml')).xpath('//w:t/text()',namespaces=NS),
                             etree.fromstring(b.read('word/footnotes.xml')).xpath('//w:t/text()',namespaces=NS))
    @unittest.skipUnless(SOURCE.exists(),'source not available')
    def test_reusable_twenty_three_page_builder_keeps_footnote(self):
        with tempfile.TemporaryDirectory() as tmp:
            out=Path(tmp)/'out.docx'
            subprocess.run([sys.executable,str(ROOT/'tools/proposal_from_text.py'),'--input',str(ROOT/'examples/proposal-text.json'),
                            '--source-docx',str(SOURCE),'--logo',str(ROOT/'assets/pasargad-mark.png'),'--output',str(out)],check=True,capture_output=True)
            with ZipFile(out) as z:
                root=etree.fromstring(z.read('word/document.xml'))
                self.assertEqual(len(root.xpath('//w:footnoteReference',namespaces=NS)),1)
                self.assertIn('word/footnotes.xml',z.namelist())
                self.assertEqual(len(root.xpath("//w:body/w:p[w:pPr/w:pageBreakBefore[not(@w:val) or @w:val='1']]",namespaces=NS)),22)
    def test_rendered_number_centers(self):
        try:
            import pymupdf
        except ImportError:
            self.skipTest('PyMuPDF not installed')
        pdf=pymupdf.open(ROOT/'pasargad-pages-5-11-yekan-render.pdf')
        expected={0:[('۱',457.075,258.645),('۵',457.075,302.485),('۲۱',457.075,346.325),('۲۹',457.075,390.645)],
                  2:[('۲',44.53,560.02)],3:[('۳',552.35,560.02)],
                  4:[('۴',44.53,560.02)],6:[('۶',44.53,560.02)]}
        for page,items in expected.items():
            spans=[s for b in pdf[page].get_text('dict')['blocks'] if b['type']==0
                   for l in b['lines'] for s in l['spans']]
            for text,x,y in items:
                candidates=[s for s in spans if s['text'].strip()==text]
                self.assertTrue(candidates,(page,text))
                self.assertTrue(any(abs((s['bbox'][0]+s['bbox'][2])/2-x)<2 and
                                    abs((s['bbox'][1]+s['bbox'][3])/2-y)<2 for s in candidates),(page,text))
    def test_reject_long_text(self):
        with tempfile.TemporaryDirectory() as tmp:
            d=json.loads((ROOT/'examples/proposal-text.json').read_text());d['cover_title']='الف'*71
            path=Path(tmp)/'input.json';path.write_text(json.dumps(d,ensure_ascii=False))
            result=subprocess.run([sys.executable,str(ROOT/'tools/proposal_from_text.py'),'--input',str(path),'--logo',str(ROOT/'assets/pasargad-mark.png'),'--output',str(Path(tmp)/'out.docx')],capture_output=True)
            self.assertNotEqual(result.returncode,0)
            self.assertIn('cover_title',result.stderr.decode())

if __name__=='__main__':unittest.main()
