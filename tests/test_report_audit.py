import sys
import tempfile
import unittest
from pathlib import Path
from docx import Document

ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/'tools'))
from audit_research_report import compare

class AuditTest(unittest.TestCase):
    def test_same_and_changed_text(self):
        with tempfile.TemporaryDirectory() as folder:
            a=Path(folder)/'a.docx';b=Path(folder)/'b.docx'
            d=Document();d.add_paragraph('متن اصلی');t=d.add_table(rows=1,cols=2)
            t.cell(0,0).text='اول';t.cell(0,1).text='دوم';d.save(a)
            same=compare(a,a)
            self.assertEqual(same['paragraphs']['missing_total'],0)
            self.assertEqual(same['tables']['changed_indices'],[])
            t.cell(0,1).text='تغییر';d.save(b)
            different=compare(a,b)
            self.assertEqual(different['paragraphs']['missing_total'],1)
            self.assertEqual(different['paragraphs']['added_total'],1)
            self.assertEqual(different['tables']['changed_indices'],[1])

if __name__=='__main__': unittest.main()
