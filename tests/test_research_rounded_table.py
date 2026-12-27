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
    def test_row_height_adapts(self):
        baseline=row_layout(CELLS)[1]
        modified=list(CELLS)
        c=modified[4];modified[4]=(*c[:4],c[4]+'\nیک خط اضافه\nخط دیگر',c[5])
        self.assertGreater(row_layout(modified)[1][0],baseline[0])
        self.assertEqual(row_layout(modified)[1][1],baseline[1])

if __name__=='__main__':unittest.main()
