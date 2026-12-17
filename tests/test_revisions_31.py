import unittest
from pathlib import Path
from zipfile import ZipFile
from lxml import etree
ROOT=Path(__file__).resolve().parents[1]
FILE=ROOT/'pasargad-proposal-revised-31.docx'
PDF=ROOT/'pasargad-revised-review.pdf'
N={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main','v':'urn:schemas-microsoft-com:vml'}
class RevisionTests(unittest.TestCase):
 def test_about_is_regular_and_pyramid_absent(self):
  with ZipFile(FILE) as z:
   r=etree.fromstring(z.read('word/document.xml'))
   for ident in ('t1689','t1690','t1691','t1692'):
    nodes=r.xpath(f'//*[@id="{ident}"]//w:rPr',namespaces=N);self.assertTrue(nodes)
    for p in nodes:self.assertEqual(p.xpath('string(w:bCs/@w:val)',namespaces=N),'0')
   self.assertEqual(len(r.xpath("//v:shape[@coordsize='1000,1000']",namespaces=N)),0)
   self.assertIn('۲۴',''.join(r.xpath('//*[@id="numbered1704"]//w:t/text() | //w:t/text()',namespaces=N)))
 def test_page_texts_centered_and_marker_inside(self):
  try:import pymupdf
  except ImportError:self.skipTest('PyMuPDF unavailable')
  doc=pymupdf.open(PDF);self.assertEqual(len(doc),5)
  # Review PDF pages: actual 4,16,20,21,23 respectively.
  marker=[s for b in doc[1].get_text('dict')['blocks'] if b['type']==0 for l in b['lines'] for s in l['spans'] if 'ج' in s['text'] and s['size']>30]
  self.assertEqual(len(marker),1);self.assertGreaterEqual(marker[0]['bbox'][1],205-1.5);self.assertLessEqual(marker[0]['bbox'][3],263+1)
  for i,cx in ((2,251.76),(3,349.96),(4,297.65)):
   spans=[s for b in doc[i].get_text('dict')['blocks'] if b['type']==0 for l in b['lines'] for s in l['spans'] if 240<s['bbox'][1]<350]
   bounds=(min(s['bbox'][0] for s in spans),min(s['bbox'][1] for s in spans),max(s['bbox'][2] for s in spans),max(s['bbox'][3] for s in spans))
   self.assertLess(abs((bounds[0]+bounds[2])/2-cx),2);self.assertLess(abs((bounds[1]+bounds[3])/2-293.37),2)
