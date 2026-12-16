import subprocess, sys, tempfile, unittest
from pathlib import Path
from zipfile import ZipFile
from lxml import etree
ROOT=Path(__file__).resolve().parents[1]
OUT=ROOT/'pasargad-pages-1-23-yekan.docx'
PREVIOUS=ROOT/'pasargad-pages-1-20-yekan.docx'
SOURCE=ROOT/'.cache/proposals/Aron-F161-پاسارگاد-پروپوزال.docx'
NS={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main','v':'urn:schemas-microsoft-com:vml'}
def paragraphs(z):return etree.fromstring(z.read('word/document.xml')).xpath('//w:body/w:p',namespaces=NS)
def text(p):return ''.join(p.xpath('.//w:t/text()',namespaces=NS))
class Pages21To23(unittest.TestCase):
 def test_content_and_editable_decorations(self):
  with ZipFile(PREVIOUS) as a,ZipFile(OUT) as b:
   prev=paragraphs(a);out=paragraphs(b)
   self.assertEqual([text(p) for p in prev],[text(p) for p in out[:len(prev)]])
   self.assertEqual([text(p) for p in out[-3:]],['۱۶','۱۷','۱۸'])
   for p in out[-3:]:
    self.assertGreaterEqual(len(p.xpath('.//v:roundrect|.//v:rect|.//v:oval',namespaces=NS)),4)
   self.assertEqual(a.read('word/footnotes.xml'),b.read('word/footnotes.xml'))
 def test_reusable_builder(self):
  with tempfile.TemporaryDirectory() as td:
   result=Path(td)/'out.docx';cmd=[sys.executable,str(ROOT/'tools/proposal_from_text.py'),'--input',str(ROOT/'examples/proposal-text.json'),'--logo',str(ROOT/'assets/pasargad-mark.png'),'--output',str(result)]
   if SOURCE.exists():cmd.extend(['--source-docx',str(SOURCE)])
   subprocess.run(cmd,check=True,capture_output=True)
   with ZipFile(result) as z:
    ps=paragraphs(z);self.assertTrue(all(text(p) not in ('۱۵','۱۶','۱۷','۱۸') for p in ps[-8:]))
 def test_rendered_numbers(self):
  try:import pymupdf
  except ImportError:self.skipTest('PyMuPDF unavailable')
  pdf=pymupdf.open(ROOT/'pasargad-pages-21-23-yekan-render.pdf');self.assertEqual(len(pdf),3)
  for i,num,x in [(0,'۱۶',44.53),(1,'۱۷',552.35),(2,'۱۸',44.53)]:
   spans=[s for b in pdf[i].get_text('dict')['blocks'] if b['type']==0 for l in b['lines'] for s in l['spans']]
   self.assertTrue(any(s['text'].strip()==num and abs((s['bbox'][0]+s['bbox'][2])/2-x)<2 and abs((s['bbox'][1]+s['bbox'][3])/2-560.02)<2 for s in spans),(i,num))
