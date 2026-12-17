import json
import sys
import unittest
from pathlib import Path
from docx import Document

ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/'tools'))
from proposal_variable import validate

class VariableMapTest(unittest.TestCase):
    def setUp(self):
        self.map=json.loads((ROOT/'plans/mellat-layout.json').read_text(encoding='utf-8'))
        self.doc=Document()
        for i in range(59): self.doc.add_paragraph('text ' + str(i))
        for i,letter in zip(self.map['axes'],['الف','ب','ج','د','ه','و']): self.doc.paragraphs[i].text=letter+'. title'
        self.doc.add_table(rows=1,cols=1);self.doc.add_table(rows=1,cols=1)

    def test_six_axes_seven_solutions_accepted(self):
        self.assertEqual(len(validate(self.doc,self.map)),10)

    def test_no_dropped_paragraphs(self):
        self.doc.add_paragraph('extra source paragraph')
        with self.assertRaisesRegex(ValueError,'Unmapped'): validate(self.doc,self.map)

    def test_no_duplicate_paragraphs(self):
        self.map['solutions'][1]=self.map['solutions'][0]
        with self.assertRaisesRegex(ValueError,'Duplicate'): validate(self.doc,self.map)

    def test_no_wrong_axis_labels(self):
        self.doc.paragraphs[23].text='الف. wrong'
        with self.assertRaisesRegex(ValueError,'Axis'): validate(self.doc,self.map)

if __name__=='__main__':unittest.main()

class DetailedVariableTest(unittest.TestCase):
    def test_nested_detail_map_and_coverage(self):
        plan=json.loads((ROOT/'plans/parsarian-layout.json').read_text(encoding='utf-8'))
        doc=Document()
        for i in range(62): doc.add_paragraph('paragraph '+str(i))
        for i,letter in zip(plan['axes'],['الف','ب','ج','د']): doc.paragraphs[i].text=letter+'. title'
        doc.add_table(rows=1,cols=1); doc.add_table(rows=1,cols=1)
        validate(doc,plan)
        plan['solution_details'][0].pop()
        with self.assertRaisesRegex(ValueError,'Unmapped'): validate(doc,plan)
