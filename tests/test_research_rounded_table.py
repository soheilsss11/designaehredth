"""Structural checks for the editable rounded-cell sample."""
import sys
import unittest
from pathlib import Path
from zipfile import ZipFile
from lxml import etree

ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/'tools'))
from build_research_rounded_table import CELLS, row_layout

class RoundedTableTest(unittest.TestCase):
    def test_editable_shapes_and_color(self):
        with ZipFile(ROOT/'research-layout-rounded-table-sample.docx') as z:
            xml=etree.fromstring(z.read('word/document.xml'))
            ns={'v':'urn:schemas-microsoft-com:vml','w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
            cells=xml.xpath('//v:roundrect[starts-with(@id,"roundedTable")]',namespaces=ns)
            self.assertEqual(len(cells),len(CELLS))
            self.assertEqual({c.get('fillcolor') for c in cells},{'#EE3D50','#D2D1D1','#808285'})
            for cell, (_,_,_,_,text,_) in zip(cells,CELLS):
                self.assertEqual(''.join(cell.xpath('.//w:t/text()',namespaces=ns)),text.replace('\n',''))
    def test_preview_text_centers(self):
        try:
            import pymupdf
        except ImportError:
            self.skipTest('PyMuPDF is optional')
        pdf = pymupdf.open(ROOT/'research-layout-rounded-table-sample-preview.pdf')
        self.assertEqual(len(pdf), 6)
        spans = [(s['bbox'],s['text']) for b in pdf[4].get_text('dict')['blocks']
                 if 'lines' in b for line in b['lines'] for s in line['spans'] if s['text'].strip()]
        keys,heights,tops,gap=row_layout(CELLS)
        for x,y,w,h,text,kind in CELLS:
            left=72+(x-93)*.6; width=w*.6
            if kind=='head':
                top=185; height=26.4
            else:
                row=keys.index(y); top=tops[row]
                span=2 if h==168 else 4 if h==342 else 1
                height=sum(heights[row:row+span])+gap*(span-1)
            boxes=[b for b,t in spans if left<(b[0]+b[2])/2<left+width
                   and top<(b[1]+b[3])/2<top+height]
            self.assertTrue(boxes,text)
            box=(min(b[0] for b in boxes),min(b[1] for b in boxes),
                 max(b[2] for b in boxes),max(b[3] for b in boxes))
            self.assertAlmostEqual((box[0]+box[2])/2,left+width/2,delta=1,msg=text)
            self.assertAlmostEqual((box[1]+box[3])/2,top+height/2,delta=1,msg=text)

    def test_row_height_adapts(self):
        baseline=row_layout(CELLS)[1]
        modified=list(CELLS)
        c=modified[4];modified[4]=(*c[:4],c[4]+'\nیک خط اضافه\nخط دیگر',c[5])
        self.assertGreater(row_layout(modified)[1][0],baseline[0])
        self.assertEqual(row_layout(modified)[1][1],baseline[1])

if __name__=='__main__':unittest.main()
