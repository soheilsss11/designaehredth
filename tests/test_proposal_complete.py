import json,subprocess,sys,tempfile,unittest
from pathlib import Path
from zipfile import ZipFile
from lxml import etree
from docx import Document
ROOT=Path(__file__).resolve().parents[1];SOURCE=ROOT/'.cache/proposals/Aron-F161-پاسارگاد-پروپوزال.docx';OUTPUT=ROOT/'pasargad-proposal-complete-32.docx'
NS={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main','v':'urn:schemas-microsoft-com:vml'}
class CompleteTest(unittest.TestCase):
 @unittest.skipUnless(SOURCE.exists(),'source unavailable')
 def test_all_source_paragraphs_and_tables_and_footnotes(self):
  s=Document(SOURCE);o=Document(OUTPUT)
  with ZipFile(OUTPUT) as z:
   root=etree.fromstring(z.read('word/document.xml'));text=''.join(root.xpath('//w:t/text()',namespaces=NS))
   for i,p in enumerate(s.paragraphs):
    if p.text.strip():self.assertIn(p.text,text,f'source paragraph {i}')
   self.assertIn(s.tables[0].cell(0,0).text,text)
   self.assertEqual(len(o.tables),1);self.assertEqual(o.tables[0].cell(0,0).text,s.tables[1].cell(0,0).text)
   self.assertEqual(len(root.xpath('//w:footnoteReference',namespaces=NS)),1)
   with ZipFile(SOURCE) as a:self.assertEqual(etree.fromstring(a.read('word/footnotes.xml')).xpath('//w:t/text()',namespaces=NS),etree.fromstring(z.read('word/footnotes.xml')).xpath('//w:t/text()',namespaces=NS))
   self.assertEqual(len(root.xpath('//w:body/w:p[w:pPr/w:pageBreakBefore[not(@w:val) or @w:val="1"]]',namespaces=NS)),31)
   cards=root.xpath('//w:body/w:p',namespaces=NS)[-6]
   self.assertEqual(len(cards.xpath('.//v:roundrect',namespaces=NS)),4)
 def test_pdf_pages_and_page_numbers(self):
  try:import pymupdf
  except ImportError:self.skipTest('PyMuPDF unavailable')
  p=pymupdf.open(ROOT/'pasargad-pages-26-32-render.pdf');self.assertEqual(len(p),7)
  for i,num in enumerate(('۲۱','۲۲','۲۳','۲۴','۲۵','۲۶')):
   spans=[s for b in p[i].get_text('dict')['blocks'] if b['type']==0 for l in b['lines'] for s in l['spans']]
   self.assertTrue(any(s['text'].strip()==num and 545<s['bbox'][1]<558 for s in spans),(i,num))
  spans=[s for b in p[1].get_text('dict')['blocks'] if b['type']==0 for l in b['lines'] for s in l['spans']]
  self.assertTrue(all(0<=s['bbox'][1]<s['bbox'][3]<=595.3 for s in spans))
 def test_no_source_builder_and_extra_example_rejected(self):
  d=json.loads((ROOT/'examples/proposal-text.json').read_text());d['cooperation_heading']='۳. همکاری تازه'
  with tempfile.TemporaryDirectory() as tmp:
   t=Path(tmp);f=t/'in.json';f.write_text(json.dumps(d,ensure_ascii=False));out=t/'out.docx'
   cmd=[sys.executable,str(ROOT/'tools/proposal_from_text.py'),'--input',str(f),'--logo',str(ROOT/'assets/pasargad-mark.png'),'--output',str(out)]
   subprocess.run(cmd,check=True,capture_output=True)
   self.assertEqual(Document(out).tables[0].cell(0,0).text,d['closing_table'])
   with ZipFile(out) as z:
    root=etree.fromstring(z.read('word/document.xml'))
    self.assertEqual(''.join(root.xpath('//*[@id="t1713"]//w:t/text()',namespaces=NS)),'همکاری تازه')
   d['example_4']='نباید حذف شود';f.write_text(json.dumps(d,ensure_ascii=False))
   p=subprocess.run(cmd,capture_output=True);self.assertNotEqual(p.returncode,0);self.assertIn('exactly three',p.stderr.decode())
