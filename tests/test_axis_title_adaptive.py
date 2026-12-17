import json, os, subprocess, sys, tempfile, unittest
from pathlib import Path
from zipfile import ZipFile
from lxml import etree
ROOT=Path(__file__).resolve().parents[1]
NS={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main','v':'urn:schemas-microsoft-com:vml'}
class AxisTitleAdaptive(unittest.TestCase):
 def test_shape_independent_of_axis_and_unfit_rejected(self):
  data=json.loads((ROOT/'examples/proposal-text.json').read_text())
  data.update(axis_a_title='الف. یک عنوان طولانی برای ارزیابی شیوه طراحی',axis_b_title='ب. موضوع کوتاه',axis_c_title='ج. عنوان کوتاه',axis_d_title='د. عنوان دیگری برای آزمودن اندازه باکس')
  with tempfile.TemporaryDirectory() as td:
   tmp=Path(td);f=tmp/'in.json';out=tmp/'out.docx';f.write_text(json.dumps(data,ensure_ascii=False))
   cmd=[sys.executable,str(ROOT/'tools/proposal_from_text.py'),'--input',str(f),'--logo',str(ROOT/'assets/pasargad-mark.png'),'--output',str(out)]
   subprocess.run(cmd,check=True,capture_output=True)
   with ZipFile(out) as z:
    r=etree.fromstring(z.read('word/document.xml'))
    for expected,width in [(' یک عنوان طولانی برای ارزیابی شیوه طراحی','width:565pt'),(' موضوع کوتاه','width:321pt'),(' عنوان کوتاه','width:321pt'),(' عنوان دیگری برای آزمودن اندازه باکس','width:565pt')]:
     hits=[s for s in r.xpath('//v:shape[v:textbox]',namespaces=NS) if ''.join(s.xpath('.//w:t/text()',namespaces=NS))==expected]
     self.assertEqual(len(hits),1,expected);self.assertIn(width,hits[0].get('style'))
   data['axis_a_title']='الف. '+'W'*46;f.write_text(json.dumps(data,ensure_ascii=False))
   p=subprocess.run(cmd,capture_output=True);self.assertNotEqual(p.returncode,0);self.assertIn('manual layout required',p.stderr.decode())
 def test_missing_font_fails_explicitly(self):
  with tempfile.TemporaryDirectory() as td:
   out=Path(td)/'o.docx';env=os.environ.copy();env['PROPOSAL_YEKAN_BOLD']=str(Path(td)/'missing.ttf')
   p=subprocess.run([sys.executable,str(ROOT/'tools/proposal_from_text.py'),'--input',str(ROOT/'examples/proposal-text.json'),'--logo',str(ROOT/'assets/pasargad-mark.png'),'--output',str(out)],capture_output=True,env=env)
   self.assertNotEqual(p.returncode,0);self.assertIn('font required',p.stderr.decode())
