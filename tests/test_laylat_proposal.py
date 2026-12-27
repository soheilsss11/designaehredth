import io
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
SOURCE=ROOT/'.cache/proposals/Aron-Laylat-پروپوزال (1).docx'
NS={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}


class LaylatProposalTest(unittest.TestCase):
    def setUp(self):
        self.plan=json.loads((ROOT/'plans/laylat-layout.json').read_text(encoding='utf8'))

    def test_structure_and_axis_labels(self):
        self.assertEqual(self.plan['axis_letters'],['الف','ب','پ','ت','ث','ج','چ'])
        self.assertEqual(len(self.plan['solutions']),6)
        self.assertEqual(len(self.plan['examples']),4)
        self.assertEqual(len(self.plan['extra_sections'][0]['items']),5)

    @unittest.skipUnless(SOURCE.is_file(), 'publisher source not available locally')
    def test_all_source_content_and_real_footnote_are_preserved(self):
        with tempfile.TemporaryDirectory() as tmp:
            out=Path(tmp)/'laylat.docx'
            subprocess.run([sys.executable,str(ROOT/'tools/proposal_variable.py'),str(SOURCE),
                            str(ROOT/'assets/laylat-mark-white.png'),str(ROOT/'plans/laylat-layout.json'),str(out)],check=True)
            subprocess.run([sys.executable,str(ROOT/'tools/audit_proposal_source.py'),str(SOURCE),str(out)],check=True)
            self.assertEqual(len(Document(out).tables),1)
            with ZipFile(out) as z:
                root=etree.fromstring(z.read('word/document.xml'))
                refs=root.xpath('//w:footnoteReference',namespaces=NS)
                self.assertEqual(len(refs),1)
                self.assertFalse(refs[0].xpath('ancestor::w:txbxContent',namespaces=NS))
                self.assertIn('ارتباط با فروش', ''.join(root.xpath('//w:t/text()',namespaces=NS)))

    @unittest.skipUnless(SOURCE.is_file(), 'publisher source not available locally')
    def test_studio_sample_and_build(self):
        from app import app
        c=app.test_client()
        self.assertEqual(c.get('/api/studio/example/laylat').status_code,200)
        data=SOURCE.read_bytes()
        analyzed=c.post('/api/studio/analyze',data={'source':(io.BytesIO(data),'input.docx')})
        self.assertEqual(analyzed.status_code,200,analyzed.get_data(as_text=True))
        result=c.post('/api/studio/build/docx',data={'source':(io.BytesIO(data),'input.docx'),
                'sha256':analyzed.json['sha256'],'plan':json.dumps(self.plan),
                'logo':(io.BytesIO((ROOT/'assets/laylat-mark-white.png').read_bytes()),'logo.png')})
        self.assertEqual(result.status_code,200,result.get_data(as_text=True) if result.is_json else '')
        self.assertTrue(result.data.startswith(b'PK'))


if __name__=='__main__':unittest.main()
