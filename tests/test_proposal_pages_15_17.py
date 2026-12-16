import json, subprocess, sys, tempfile, unittest
from pathlib import Path
from zipfile import ZipFile
from lxml import etree
ROOT=Path(__file__).resolve().parents[1]
SOURCE=ROOT/'.cache/proposals/Aron-F161-پاسارگاد-پروپوزال.docx'
OUT=ROOT/'pasargad-pages-1-17-yekan.docx'
NS={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
def paragraphs(z):return etree.fromstring(z.read('word/document.xml')).xpath('//w:body/w:p',namespaces=NS)
def text(p):return ''.join(p.xpath('.//w:t/text()',namespaces=NS))
class Pages15To17(unittest.TestCase):
 @unittest.skipUnless(SOURCE.exists(),'original source unavailable')
 def test_text_and_footnote(self):
  with ZipFile(SOURCE) as src, ZipFile(OUT) as out:
   a=paragraphs(src);b=paragraphs(out)
   for result,index,num in zip(b[-3:],[18,19,20],['۱۰','۱۱','۱۲']):self.assertEqual(text(result),num+text(a[index]))
   self.assertEqual(etree.fromstring(src.read('word/footnotes.xml')).xpath('//w:t/text()',namespaces=NS),etree.fromstring(out.read('word/footnotes.xml')).xpath('//w:t/text()',namespaces=NS))
 def test_new_fields_and_label_validation(self):
  data=json.loads((ROOT/'examples/proposal-text.json').read_text());data.update(axis_b_description='متن جدید محور دوم',axis_c_title='ج. عنوان جدید',axis_c_description='متن جدید محور سوم')
  with tempfile.TemporaryDirectory() as td:
   p=Path(td);(p/'input.json').write_text(json.dumps(data,ensure_ascii=False));out=p/'out.docx'
   cmd=[sys.executable,str(ROOT/'tools/proposal_from_text.py'),'--input',str(p/'input.json'),'--logo',str(ROOT/'assets/pasargad-mark.png'),'--output',str(out)]
   subprocess.run(cmd,check=True,capture_output=True)
   with ZipFile(out) as z:
    full=''.join(etree.fromstring(z.read('word/document.xml')).xpath('//w:t/text()',namespaces=NS))
    for key in ('axis_b_description','axis_c_description'):self.assertIn(data[key],full)
    self.assertIn('عنوان جدید',full)
   data['axis_c_title']='د. اشتباه';(p/'input.json').write_text(json.dumps(data,ensure_ascii=False))
   self.assertNotEqual(subprocess.run(cmd,capture_output=True).returncode,0)
 def test_pdf_count(self):
  try:import pymupdf
  except ImportError:self.skipTest('PyMuPDF unavailable')
  self.assertEqual(len(pymupdf.open(ROOT/'pasargad-pages-15-17-yekan-render.pdf')),3)
