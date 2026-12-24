import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile
from lxml import etree
from docx import Document

ROOT=Path(__file__).resolve().parents[1]
SOURCE=ROOT/'.cache/proposals/Aron-Rightel-پروپوزال.docx'
NS={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}


class RightelBuildTest(unittest.TestCase):
    def test_plan_covers_seven_axes_and_five_examples(self):
        plan=json.loads((ROOT/'plans/rightel-layout.json').read_text(encoding='utf-8'))
        self.assertEqual(len(plan['axes']),7)
        self.assertEqual(len(plan['solutions']),7)
        self.assertEqual(len(plan['examples']),5)

    @unittest.skipUnless((ROOT/'font/YekanBakh-Bold.ttf').is_file(), 'licensed font not available')
    def test_long_unbreakable_example_is_rejected(self):
        sys.path.insert(0,str(ROOT/'tools'))
        from proposal_variable import example_line_count
        with self.assertRaisesRegex(ValueError,'too wide'):
            example_line_count('W'*1000)

    @unittest.skipUnless(SOURCE.is_file(), 'Rightel source not available locally')
    def test_build_preserves_source_and_places_note_in_document_body(self):
        with tempfile.TemporaryDirectory() as temp:
            output=Path(temp)/'proposal.docx'
            subprocess.run([sys.executable,str(ROOT/'tools/proposal_variable.py'),str(SOURCE),
                            str(ROOT/'assets/rightel-mark-white.png'),str(ROOT/'plans/rightel-layout.json'),
                            str(output)],cwd=ROOT,check=True)
            subprocess.run([sys.executable,str(ROOT/'tools/audit_proposal_source.py'),str(SOURCE),str(output)],check=True)
            self.assertEqual(len(Document(output).tables),1)
            with ZipFile(output) as archive:
                doc=etree.fromstring(archive.read('word/document.xml'))
                refs=doc.xpath('//w:footnoteReference',namespaces=NS)
                self.assertEqual(len(refs),1)
                self.assertFalse(refs[0].xpath('ancestor::w:txbxContent',namespaces=NS))
                text=''.join(doc.xpath('//w:t/text()',namespaces=NS))
                for keyword in ('Ofcom','Huawei','Deutsche Telekom','Johnson & Johnson','Tata Sons'):
                    self.assertIn(keyword,text)


if __name__=='__main__':unittest.main()
