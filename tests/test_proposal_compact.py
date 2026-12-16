import json,subprocess,sys,tempfile,unittest
from pathlib import Path
from zipfile import ZipFile
from lxml import etree
ROOT=Path(__file__).resolve().parents[1];SOURCE=ROOT/'.cache/proposals/Aron-F161-پاسارگاد-پروپوزال.docx';OUT=ROOT/'pasargad-pages-1-25-compact.docx'
NS={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main','v':'urn:schemas-microsoft-com:vml'}
def pars(z):return etree.fromstring(z.read('word/document.xml')).xpath('//w:body/w:p',namespaces=NS)
def text(p):return ''.join(p.xpath('.//w:t/text()',namespaces=NS))
class CompactTest(unittest.TestCase):
 @unittest.skipUnless(SOURCE.exists(),'source unavailable')
 def test_source_content_no_placeholder_pages(self):
  with ZipFile(SOURCE) as a,ZipFile(OUT) as b:
   src=pars(a);out=pars(b);alltext=''.join(text(p) for p in out)
   for i in (21,22,23,24,25,26,*range(27,37)):
    self.assertIn(text(src[i]),alltext,'paragraph '+str(i))
   self.assertTrue(all(text(p) not in ('۱۵','۱۶','۱۷','۱۸') for p in out[-8:]))
   self.assertEqual(etree.fromstring(a.read('word/footnotes.xml')).xpath('//w:t/text()',namespaces=NS),etree.fromstring(b.read('word/footnotes.xml')).xpath('//w:t/text()',namespaces=NS))
   self.assertEqual(len(out[-2].xpath('.//v:shape[@path]',namespaces=NS)),15)
   self.assertEqual(len(out[-1].xpath('.//v:roundrect',namespaces=NS)),5)
   self.assertIn('—',alltext)
 def test_render_and_layout(self):
  try:import pymupdf
  except ImportError:self.skipTest('PyMuPDF unavailable')
  p=pymupdf.open(ROOT/'pasargad-pages-20-25-compact-render.pdf');self.assertEqual(len(p),6)
  for idx,num in enumerate(('۱۵','۱۶','۱۷','۱۸','۱۹','۲۰')):
   spans=[s for b in p[idx].get_text('dict')['blocks'] if b['type']==0 for l in b['lines'] for s in l['spans']]
   self.assertTrue(any(s['text'].strip()==num for s in spans),(idx,num))
  # All five descriptions fit inside their individual outlined rows.
  spans=[s for b in p[5].get_text('dict')['blocks'] if b['type']==0 for l in b['lines'] for s in l['spans']]
  for y in (43,139,235,331,427):
   lines=[s for s in spans if y+25-.1<=s['bbox'][1]<y+80 and s['size']<9]
   self.assertTrue(lines);self.assertLessEqual(max(s['bbox'][3] for s in lines),y+82)
 def test_reject_extra_solutions(self):
  data=json.loads((ROOT/'examples/proposal-text.json').read_text());data['solution_6_title']='۶. اضافه'
  with tempfile.TemporaryDirectory() as tmp:
   f=Path(tmp)/'in.json';f.write_text(json.dumps(data,ensure_ascii=False))
   p=subprocess.run([sys.executable,str(ROOT/'tools/proposal_from_text.py'),'--input',str(f),'--logo',str(ROOT/'assets/pasargad-mark.png'),'--output',str(Path(tmp)/'o.docx')],capture_output=True)
   self.assertNotEqual(p.returncode,0);self.assertIn('exactly five',p.stderr.decode())
