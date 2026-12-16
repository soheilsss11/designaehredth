import json,subprocess,sys,tempfile,unittest
from pathlib import Path
from zipfile import ZipFile
from lxml import etree
ROOT=Path(__file__).resolve().parents[1]
OUT=ROOT/'pasargad-pages-1-26-yekan.docx';PREV=ROOT/'pasargad-pages-1-23-yekan.docx'
SOURCE=ROOT/'.cache/proposals/Aron-F161-پاسارگاد-پروپوزال.docx'
NS={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main','v':'urn:schemas-microsoft-com:vml'}
def pars(z):return etree.fromstring(z.read('word/document.xml')).xpath('//w:body/w:p',namespaces=NS)
def text(p):return ''.join(p.xpath('.//w:t/text()',namespaces=NS))
class Pages24To26(unittest.TestCase):
 @unittest.skipUnless(SOURCE.exists(),'source unavailable')
 def test_conclusions_and_footnote(self):
  with ZipFile(SOURCE) as a,ZipFile(PREV) as b,ZipFile(OUT) as c:
   src=pars(a);prev=pars(b);out=pars(c)
   self.assertEqual([text(p) for p in prev],[text(p) for p in out[:len(prev)]])
   self.assertEqual(text(out[-3]),'۱۹'+text(src[23]));self.assertEqual(text(out[-2]),'۲۰'+text(src[24]))
   self.assertIn('راه\u200cحل چیست؟',text(out[-1]));self.assertIn('۲۱',text(out[-1]))
   self.assertEqual(etree.fromstring(a.read('word/footnotes.xml')).xpath('//w:t/text()',namespaces=NS),etree.fromstring(c.read('word/footnotes.xml')).xpath('//w:t/text()',namespaces=NS))
   for p in out[-3:-1]:self.assertEqual(len(p.xpath('.//v:roundrect',namespaces=NS)),1)
 def test_generic_input_and_mismatch(self):
  d=json.loads((ROOT/'examples/proposal-text.json').read_text());d.update(situation_conclusion_1='جمع بندی تازه اول',situation_conclusion_2='جمع بندی تازه دوم',solution_heading='۲. پاسخ تازه')
  with tempfile.TemporaryDirectory() as td:
   path=Path(td);f=path/'in.json';out=path/'out.docx';f.write_text(json.dumps(d,ensure_ascii=False))
   cmd=[sys.executable,str(ROOT/'tools/proposal_from_text.py'),'--input',str(f),'--logo',str(ROOT/'assets/pasargad-mark.png'),'--output',str(out)]
   subprocess.run(cmd,check=True,capture_output=True)
   with ZipFile(out) as z:
    values=[text(p) for p in pars(z)];combined=''.join(values);self.assertIn(d['situation_conclusion_1'],combined);self.assertIn(d['situation_conclusion_2'],combined);self.assertIn('پاسخ تازه',combined)
   d['situation_conclusion_1']='الف'*351;f.write_text(json.dumps(d,ensure_ascii=False));self.assertNotEqual(subprocess.run(cmd,capture_output=True).returncode,0)
 def test_pdf_numbers(self):
  try:import pymupdf
  except ImportError:self.skipTest('PyMuPDF unavailable')
  pdf=pymupdf.open(ROOT/'pasargad-pages-24-26-yekan-render.pdf');self.assertEqual(len(pdf),3)
  for i,num,x in [(0,'۱۹',552.35),(1,'۲۰',44.53),(2,'۲۱',552.35)]:
   spans=[s for b in pdf[i].get_text('dict')['blocks'] if b['type']==0 for l in b['lines'] for s in l['spans']]
   self.assertTrue(any(s['text'].strip()==num and abs((s['bbox'][0]+s['bbox'][2])/2-x)<2 and abs((s['bbox'][1]+s['bbox'][3])/2-560.02)<2 for s in spans))
