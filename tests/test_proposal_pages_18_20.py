import json, subprocess, sys, tempfile, unittest
from pathlib import Path
from zipfile import ZipFile
from lxml import etree
ROOT=Path(__file__).resolve().parents[1]
SOURCE=ROOT/'.cache/proposals/Aron-F161-پاسارگاد-پروپوزال.docx'
OUT=ROOT/'pasargad-pages-1-20-yekan.docx'
PREVIOUS=ROOT/'pasargad-pages-1-17-yekan.docx'
NS={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main','v':'urn:schemas-microsoft-com:vml'}
def pars(z):return etree.fromstring(z.read('word/document.xml')).xpath('//w:body/w:p',namespaces=NS)
def text(p):return ''.join(p.xpath('.//w:t/text()',namespaces=NS))
class Pages18To20(unittest.TestCase):
 @unittest.skipUnless(SOURCE.exists(),'original source unavailable')
 def test_source_and_footnote(self):
  with ZipFile(SOURCE) as a,ZipFile(OUT) as b:
   src=pars(a);out=pars(b)
   self.assertEqual(text(out[-3]),'۱۳'+text(src[21]));self.assertEqual(text(out[-2]),'۱۴'+text(src[22]));self.assertEqual(text(out[-1]),'۱۵')
   self.assertEqual(etree.fromstring(a.read('word/footnotes.xml')).xpath('//w:t/text()',namespaces=NS),etree.fromstring(b.read('word/footnotes.xml')).xpath('//w:t/text()',namespaces=NS))
   self.assertGreaterEqual(len(out[-1].xpath('.//v:roundrect|.//v:rect|.//v:oval',namespaces=NS)),4)
 def test_previous_content_unchanged(self):
  with ZipFile(PREVIOUS) as a,ZipFile(OUT) as b:
   before=pars(a);after=pars(b)
   self.assertEqual([text(p) for p in before],[text(p) for p in after[:len(before)]])
 def test_generic_source_and_label_validation(self):
  data=json.loads((ROOT/'examples/proposal-text.json').read_text());data.update(axis_d_title='د. موضوع تازه',axis_d_description='متن جدید محور چهارم')
  with tempfile.TemporaryDirectory() as td:
   p=Path(td);f=p/'in.json';out=p/'out.docx';f.write_text(json.dumps(data,ensure_ascii=False))
   cmd=[sys.executable,str(ROOT/'tools/proposal_from_text.py'),'--input',str(f),'--logo',str(ROOT/'assets/pasargad-mark.png'),'--output',str(out)]
   subprocess.run(cmd,check=True,capture_output=True)
   with ZipFile(out) as z:
    body=''.join(text(p) for p in pars(z));self.assertIn(data['axis_d_description'],body);self.assertIn('موضوع تازه',body)
   data['axis_d_title']='ه. نادرست';f.write_text(json.dumps(data,ensure_ascii=False))
   self.assertNotEqual(subprocess.run(cmd,capture_output=True).returncode,0)
 def test_pdf_page_numbers_and_geometry(self):
  try:import pymupdf
  except ImportError:self.skipTest('PyMuPDF unavailable')
  pdf=pymupdf.open(ROOT/'pasargad-pages-18-20-yekan-render.pdf');self.assertEqual(len(pdf),3)
  for page,number,x in [(0,'۱۳',552.35),(1,'۱۴',44.53),(2,'۱۵',552.35)]:
   spans=[s for b in pdf[page].get_text('dict')['blocks'] if b['type']==0 for l in b['lines'] for s in l['spans']]
   self.assertTrue(any(s['text'].strip()==number and abs((s['bbox'][0]+s['bbox'][2])/2-x)<2 and abs((s['bbox'][1]+s['bbox'][3])/2-560.02)<2 for s in spans))
