import re
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile
from lxml import etree

ROOT=Path(__file__).resolve().parents[1]
SOURCE=ROOT/'.cache/proposals/Aron-F161-پاسارگاد-پروپوزال.docx'
OUTPUT=ROOT/'pasargad-pages-1-14-yekan.docx'
PREVIOUS=ROOT/'pasargad-pages-1-11-yekan.docx'
NS={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}

def body(z):return etree.fromstring(z.read('word/document.xml')).xpath('//w:body/w:p',namespaces=NS)
def text(node):return ''.join(node.xpath('.//w:t/text()',namespaces=NS))

class Pages12To14Test(unittest.TestCase):
    def test_prior_eleven_page_paragraphs_are_untouched(self):
        with ZipFile(PREVIOUS) as a,ZipFile(OUTPUT) as b:
            before,after=body(a),body(b)
            self.assertGreater(len(after),len(before))
            for p,q in zip(before,after):
                self.assertEqual(etree.tostring(p,method='c14n',exclusive=True),etree.tostring(q,method='c14n',exclusive=True))
    @unittest.skipUnless(SOURCE.exists(),'source unavailable')
    def test_original_axis_text_and_real_footnote(self):
        with ZipFile(SOURCE) as a,ZipFile(OUTPUT) as b:
            src=body(a);result=body(b);texts=[text(p) for p in result]
            self.assertEqual(text(result[-3]),'۷'+text(src[15]))
            self.assertEqual(text(result[-2]),'۸'+text(src[16]))
            self.assertEqual(text(result[-1]),'۹'+text(src[17]))
            x=etree.fromstring(a.read('word/footnotes.xml'));y=etree.fromstring(b.read('word/footnotes.xml'))
            self.assertEqual(x.xpath('//w:t/text()',namespaces=NS),y.xpath('//w:t/text()',namespaces=NS))
    def test_builder_uses_new_customer_axis_text(self):
        import json
        with tempfile.TemporaryDirectory() as tmp:
            tmp=Path(tmp);data=json.loads((ROOT/'examples/proposal-text.json').read_text(encoding='utf-8'))
            data.update({'cover_title':'طرح نمونه تازه','cover_subtitle':'همکاری نمونه تازه',
                         'metadata':'اطلاعات نمونه تازه','axis_a_title':'الف. موضوع تازه اول',
                         'axis_a_description':'این متن تازه برای بررسی محور نخست است.',
                         'axis_b_title':'ب. موضوع تازه دوم'})
            path=tmp/'input.json';path.write_text(json.dumps(data,ensure_ascii=False),encoding='utf-8')
            out=tmp/'out.docx'
            subprocess.run([sys.executable,str(ROOT/'tools/proposal_from_text.py'),'--input',str(path),
                            '--logo',str(ROOT/'assets/pasargad-mark.png'),'--output',str(out)],check=True,capture_output=True)
            with ZipFile(out) as z:
                r=etree.fromstring(z.read('word/document.xml'))
                values=[''.join(p.xpath('.//w:t/text()',namespaces=NS)) for p in r.xpath('//w:body//w:p',namespaces=NS)]
                for expected in (data['cover_title'],data['metadata'],data['axis_a_description']):
                    self.assertIn(expected,values)
                combined=''.join(r.xpath('//w:t/text()',namespaces=NS))
                self.assertIn(data['axis_a_title'],combined)
                self.assertIn(data['axis_b_title'],combined)
                self.assertNotIn('الف. اطلاعات قابل اقدام در لحظه اختلال',combined)
    def test_builder_rejects_wrong_axis_label(self):
        import json
        with tempfile.TemporaryDirectory() as tmp:
            tmp=Path(tmp);data=json.loads((ROOT/'examples/proposal-text.json').read_text(encoding='utf-8'))
            data['axis_b_title']='ج. عنوان اشتباه'
            path=tmp/'input.json';path.write_text(json.dumps(data,ensure_ascii=False),encoding='utf-8')
            proc=subprocess.run([sys.executable,str(ROOT/'tools/proposal_from_text.py'),'--input',str(path),
                                 '--logo',str(ROOT/'assets/pasargad-mark.png'),'--output',str(tmp/'out.docx')],capture_output=True)
            self.assertNotEqual(proc.returncode,0)
            self.assertIn('axis_b_title',proc.stderr.decode())
    def test_reference_page_numbers_center_in_local_render(self):
        try:import pymupdf
        except ImportError:self.skipTest('PyMuPDF not installed')
        f=pymupdf.open(ROOT/'pasargad-pages-12-14-yekan-render.pdf');self.assertEqual(len(f),3)
        for i,(val,cx) in enumerate((('۷',552.35),('۸',44.53),('۹',552.35))):
            spans=[s for b in f[i].get_text('dict')['blocks'] if b['type']==0 for l in b['lines'] for s in l['spans']]
            matches=[s for s in spans if s['text'].strip()==val]
            self.assertTrue(matches,(i,val))
            self.assertTrue(any(abs((s['bbox'][0]+s['bbox'][2])/2-cx)<2 and abs((s['bbox'][1]+s['bbox'][3])/2-560.02)<2 for s in matches),(i,val))

if __name__=='__main__':unittest.main()
