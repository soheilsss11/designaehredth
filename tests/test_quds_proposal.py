import io
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile
from lxml import etree
from app import app

ROOT=Path(__file__).resolve().parents[1]
SOURCE=ROOT/'.cache/quds-source.docx'
NS={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}

class QudsProposalTests(unittest.TestCase):
    def test_plan_and_sample(self):
        response=app.test_client().get('/api/studio/example/quds')
        self.assertEqual(response.status_code,200)
        self.assertEqual(response.json['axis_letters'],['الف','ب','پ','ت','ث','ج'])
        self.assertEqual(len(response.json['solutions']),6)
        self.assertEqual(len(response.json['examples']),4)

    @unittest.skipUnless(SOURCE.exists(), 'source not present')
    def test_source_preserved_and_studio_build(self):
        client=app.test_client();src=SOURCE.read_bytes();logo=(ROOT/'assets/quds-mark-white.png').read_bytes()
        analyzed=client.post('/api/studio/analyze',data={'source':(io.BytesIO(src),'quds.docx')})
        self.assertEqual(analyzed.status_code,200,analyzed.get_data(as_text=True))
        plan=json.loads((ROOT/'plans/quds-layout.json').read_text(encoding='utf8'))
        built=client.post('/api/studio/build/docx',data={'source':(io.BytesIO(src),'quds.docx'),
            'sha256':analyzed.json['sha256'],'plan':json.dumps(plan),'logo':(io.BytesIO(logo),'logo.png')})
        self.assertEqual(built.status_code,200,built.get_data(as_text=True) if built.is_json else '')
        with tempfile.TemporaryDirectory() as tmp:
            path=Path(tmp)/'result.docx';path.write_bytes(built.data)
            subprocess.run([sys.executable,str(ROOT/'tools/audit_proposal_source.py'),str(SOURCE),str(path)],check=True)
            with ZipFile(path) as z:
                root=etree.fromstring(z.read('word/document.xml'))
                refs=root.xpath('//w:footnoteReference',namespaces=NS)
                self.assertEqual(len(refs),1)
                self.assertFalse(refs[0].xpath('ancestor::w:txbxContent',namespaces=NS))

if __name__=='__main__':unittest.main()
