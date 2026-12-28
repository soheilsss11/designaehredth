"""Regression checks for the rounded, content-preserving report build."""
import collections
import json
import re
import sys
import unittest
from pathlib import Path
from zipfile import ZipFile
from docx import Document
from lxml import etree

ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/'tools'))
from audit_research_report import compare

class FullReportTest(unittest.TestCase):
    def test_cover_rounded_shapes_footer(self):
        with ZipFile(ROOT/'research-report-rounded.docx') as z:
            root=etree.fromstring(z.read('word/document.xml'))
            ns={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
            cover=root.xpath('//*[local-name()="Choice"]//w:txbxContent/w:p',namespaces=ns)
            self.assertEqual([''.join(p.xpath('.//w:t/text()',namespaces=ns)) for p in cover[:3]],[
                'گزارش هوشمندی بازار',
                'انتشارات لیلة‌القدر (عین‌صاد) | بازار کتاب ایران با الگوبرداری از ناشران جهانی',
                '۱۴۰۵'])
            cells=root.xpath('//*[local-name()="roundrect" and starts-with(@id,"reportCell")]')
            self.assertEqual(len(cells),6887)
            self.assertEqual({c.get('fillcolor') for c in cells},{'#EE3D50','#D2D1D1','#808285'})
            for c in cells:
                self.assertTrue(c.xpath('.//*[local-name()="jc" and @w:val="center"]',namespaces=ns))
                self.assertIn('v-text-anchor:middle',c.get('style'))
                textbox=c.xpath('./*[local-name()="textbox"]')[0]
                self.assertIn('mso-fit-shape-to-text:t',textbox.get('style'))
                spacing=c.xpath('.//*[local-name()="pPr"]/*[local-name()="spacing"]')
                self.assertTrue(all(x.get('{%s}before' % ns['w'])=='0' for x in spacing))
                height=float(re.search(r'height:([0-9.]+)pt',c.get('style')).group(1))
                self.assertGreaterEqual(height,30, 'Every textbox needs spare vertical room')
            for row in root.xpath('//w:tr',namespaces=ns):
                shapes=row.xpath('.//*[local-name()="roundrect" and starts-with(@id,"reportCell")]')
                heights={re.search(r'height:([0-9.]+)pt',shape.get('style')).group(1) for shape in shapes}
                self.assertLessEqual(len(heights),1, 'A row must size all its shapes together')
            self.assertFalse(root.xpath('//w:tblStyle[@w:val="TableGrid"]',namespaces=ns))
            self.assertFalse(root.xpath('//w:tblBorders/*[not(@w:val="nil")]|//w:tcBorders/*[not(@w:val="nil")]',namespaces=ns))
            self.assertNotIn('تاریخ برش داده: ۲۴ نوامبر ۲۰۲۶ برابر با ۳ آذر ۱۴۰۵ · آخرین داده بازار: کاغذ و تعرفه‌های آبان ۱۴۰۵', ''.join(root.xpath('//w:body/w:p//w:t/text()',namespaces=ns)))
            footer=z.read('word/footer1.xml').decode('utf8')
            self.assertIn('centeredPageNumber',footer);self.assertIn(' PAGE ',footer)
            self.assertIn('w:val="center"',footer)
        self.assertEqual(len(Document(ROOT/'research-report-rounded.docx').tables),193)
    def test_source_preservation_when_present(self):
        source=ROOT/'.cache/report/source.docx'
        if not source.exists():self.skipTest('Original report is not stored in this branch')
        out=ROOT/'research-report-rounded.docx';report=compare(source,out)
        self.assertEqual(report['tables']['changed_indices'],[])
        self.assertEqual(report['embedded_images']['missing_total'],0)
        self.assertEqual(report['hyperlinks']['missing_total'],0)
        self.assertEqual(report['hyperlinks']['added_total'],0)
        self.assertEqual(report['bookmarks']['missing_total'],0)
        self.assertEqual(report['paragraphs']['missing_total'],3)
        self.assertEqual(report['paragraphs']['added_total'],2)
        a=Document(source);b=Document(out)
        self.assertEqual([p.text for p in a.paragraphs[3:] if p.text.strip() and not p.text.startswith('تاریخ برش داده: ۲۴ نوامبر ۲۰۲۶')],
                         [p.text for p in b.paragraphs if p.text.strip()])
        self.assertEqual(report['source_counts']['image_uses'],27)
    def test_approved_word_sample_matches_full_report(self):
        full=Document(ROOT/'research-report-rounded.docx')
        sample=Document(ROOT/'research-report-word-fit-test.docx')
        for sample_index,full_index in enumerate((4,9,61)):
            full_shapes=full.tables[full_index]._tbl.xpath('.//*[local-name()="roundrect" and starts-with(@id,"reportCell")]')
            sample_shapes=sample.tables[sample_index]._tbl.xpath('.//*[local-name()="roundrect" and starts-with(@id,"reportCell")]')
            self.assertEqual([etree.tostring(x) for x in full_shapes],
                             [etree.tostring(x) for x in sample_shapes])

    def test_center_calibration(self):
        data=json.loads((ROOT/'plans/research-report-centering.json').read_text())
        self.assertEqual(data['shape_count'],6887)
        self.assertEqual(len(data['grow_row_containing_shapes']),3)

if __name__=='__main__':unittest.main()
