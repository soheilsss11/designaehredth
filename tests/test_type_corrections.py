from pathlib import Path
from zipfile import ZipFile
from lxml import etree
import unittest
ROOT=Path(__file__).resolve().parents[1];DOC=ROOT/'pasargad-proposal-type-corrections-31.docx';PDF=ROOT/'pasargad-type-corrections-review.pdf'
N={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main','v':'urn:schemas-microsoft-com:vml'}
class TypeCorrections(unittest.TestCase):
 def test_editable_superscript_font_sizes_regular(self):
  with ZipFile(DOC) as z:
   r=etree.fromstring(z.read('word/document.xml'))
   self.assertEqual(r.xpath('string(//*[@id="t1690"]//w:r[w:rPr/w:vertAlign[@w:val="superscript"]]/w:t)',namespaces=N),'1')
   self.assertIn('تمام خدمت1',''.join(r.xpath('//*[@id="t1690"]//w:t/text()',namespaces=N)))
   for ident in ('t1689','t1690','t1691','t1692','t1708','t1709'):
    for p in r.xpath(f'//*[@id="{ident}"]//w:rPr',namespaces=N):self.assertEqual(p.xpath('string(w:bCs/@w:val)',namespaces=N),'0')
   self.assertEqual(r.xpath('string(//*[@id="t1690"]//w:szCs/@w:val)',namespaces=N),'17')
   self.assertEqual(r.xpath('string(//*[@id="t1671"]//w:szCs/@w:val)',namespaces=N),'20')
 def test_single_line_and_centered_badges(self):
  try:import pymupdf
  except ImportError:self.skipTest('PyMuPDF unavailable')
  p=pymupdf.open(PDF);self.assertEqual(len(p),4)
  spans=[s for b in p[3].get_text('dict')['blocks'] if b['type']==0 for l in b['lines'] for s in l['spans']]
  title=[s for s in spans if 'یک صدای هماهنگ' in s['text']];self.assertEqual(len(title),1);self.assertIn('متفاوت',title[0]['text']);self.assertLess(title[0]['bbox'][2],595)
  page=p[2];pix=page.get_pixmap(matrix=pymupdf.Matrix(5,5),alpha=False)
  for x,y in ((457.1,258.65),(457.1,302.5),(457.1,346.35),(457.1,390.65)):
   pixels=[]
   for iy in range(round((y-4.3)*5),round((y+4.3)*5)):
    for ix in range(round((x-4.3)*5),round((x+4.3)*5)):
     xx,yy=ix/5,iy/5
     if (xx-x)**2+(yy-y)**2>=4.3**2:continue
     off=iy*pix.stride+ix*pix.n;r,g,b=pix.samples[off:off+3]
     if r>130 and g<185 and b<185 and r>g*1.25:pixels.append((xx,yy))
   self.assertTrue(pixels)
   self.assertLess(abs(sum(a for a,b in pixels)/len(pixels)-x),.8)
   self.assertLess(abs(sum(b for a,b in pixels)/len(pixels)-y),.8)
