"""Structural regression checks for the separate research-layout sample."""
import io
import unittest
from pathlib import Path
from zipfile import ZipFile
from lxml import etree
from docx import Document

ROOT = Path(__file__).resolve().parents[1]

class ResearchSampleTest(unittest.TestCase):
    def test_table_and_editable_chart(self):
        path = ROOT / 'research-layout-table-chart-sample.docx'
        doc = Document(path)
        self.assertEqual(len(doc.tables), 1)
        self.assertEqual(len(doc.tables[0].rows), 7)
        self.assertIn('ماه', doc.tables[0].cell(0, 0).text)
        with ZipFile(path) as z:
            self.assertIn('word/charts/chart1.xml', z.namelist())
            self.assertIn('word/embeddings/chart-data.xlsx', z.namelist())
            with ZipFile(io.BytesIO(z.read('word/embeddings/chart-data.xlsx'))) as x:
                self.assertIn('xl/workbook.xml', x.namelist())
                sheet = x.read('xl/worksheets/sheet1.xml')
                for n in (b'298', b'140', b'100'):
                    self.assertIn(n, sheet)
            rels = z.read('word/charts/_rels/chart1.xml.rels')
            self.assertIn(b'chart-data.xlsx', rels)
            for name in ('image1.jpeg','image2.jpg','image3.jpg'):
                with ZipFile(ROOT / 'templates/research-layout/reference.docx') as src:
                    self.assertEqual(z.read('word/media/'+name), src.read('word/media/'+name))
            root=etree.fromstring(z.read('word/document.xml'))
            ns={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
            self.assertEqual(len(root.xpath('//w:txbxContent',namespaces=ns)),2)

if __name__ == '__main__': unittest.main()
