import io
import json
import unittest
from pathlib import Path
from unittest.mock import patch,Mock
from docx import Document
from app import app
from studio_workflow import parse_map

ROOT=Path(__file__).resolve().parents[1]

def doc_bytes():
    d=Document()
    for i in range(59):d.add_paragraph('text '+str(i))
    for i,l in zip([15,17,19,21,23,25],['الف','ب','ج','د','ه','و']):d.paragraphs[i].text=l+'. title'
    d.add_table(rows=1,cols=1).cell(0,0).text='metadata'
    d.add_table(rows=1,cols=1).cell(0,0).text='closing'
    b=io.BytesIO();d.save(b);return b.getvalue()

class StudioTests(unittest.TestCase):
    def setUp(self):self.client=app.test_client();self.plan=json.loads((ROOT/'plans/mellat-layout.json').read_text());self.raw=doc_bytes()
    def post(self,path,**values):
        return self.client.post(path,data={**values,'source':(io.BytesIO(self.raw),'input.docx')},content_type='multipart/form-data')
    def test_home_and_provider(self):
        r=self.client.get('/');self.assertIn('Kaya AI',r.get_data(as_text=True));r.close()
        r=self.client.get('/studio.js');self.assertIn('https://kayaai.ir/api',r.get_data(as_text=True));r.close()
    def test_inspect_local_does_not_need_api(self):
        r=self.post('/api/studio/analyze');self.assertEqual(r.status_code,200);self.assertEqual(len(r.json['paragraphs']),59);self.assertIsNone(r.json['plan'])
    @patch('studio_workflow.socket.getaddrinfo',return_value=[(2,1,6,'',('8.8.8.8',443))])
    @patch('studio_workflow.requests.post')
    def test_kaya_map_is_validated_and_goes_to_documented_endpoint(self,post,dns):
        post.return_value=Mock(ok=True,json=lambda:{'choices':[{'message':{'content':json.dumps(self.plan)}}]})
        r=self.post('/api/studio/analyze',use_ai='1',base='https://kayaai.ir/api',key='sample',model='model')
        self.assertEqual(r.status_code,200);self.assertEqual(r.json['plan'],self.plan)
        self.assertEqual(post.call_args.args[0],'https://kayaai.ir/api/chat/completions')
        self.assertEqual(post.call_args.kwargs['headers']['Authorization'],'Bearer sample')
        self.assertFalse(post.call_args.kwargs['allow_redirects'])
    def test_unmapped_and_reordered_fail(self):
        plan=dict(self.plan);plan['solutions']=plan['solutions'][:-1]
        with self.assertRaises(ValueError):parse_map(plan,Document(io.BytesIO(self.raw)))
        plan=dict(self.plan);plan['examples']=list(reversed(plan['examples']))
        with self.assertRaisesRegex(ValueError,'ترتیب'):parse_map(plan,Document(io.BytesIO(self.raw)))
    def test_modified_doc_and_invalid_logo_rejected(self):
        r=self.post('/api/studio/build/docx',sha256='wrong',plan=json.dumps(self.plan),logo=(io.BytesIO(b'not png'),'logo.png'))
        self.assertEqual(r.status_code,400);self.assertIn('تغییر',r.json['error'])
    def test_changed_pasted_text_rejected(self):
        values={'text':'first\nsecond\n','metadata':'meta','closing':'end'}
        a=self.client.post('/api/studio/analyze',data=values)
        self.assertEqual(a.status_code,200)
        values['text']+='changed'
        r=self.client.post('/api/studio/build/docx',data={**values,'text_signature':a.json['text_signature'],'plan':'{}'})
        self.assertEqual(r.status_code,400);self.assertIn('تغییر',r.json['error'])
    def test_nontrivial_footer_rejected(self):
        d=Document(io.BytesIO(self.raw));d.sections[0].footer.paragraphs[0].text='original confidential footer'
        b=io.BytesIO();d.save(b)
        r=self.client.post('/api/studio/analyze',data={'source':(io.BytesIO(b.getvalue()),'source.docx')})
        self.assertEqual(r.status_code,400);self.assertIn('پابرگ',r.json['error'])
    def test_invalid_doc_rejected(self):
        r=self.client.post('/api/studio/analyze',data={'source':(io.BytesIO(b'bad'),'bad.docx')});self.assertEqual(r.status_code,400)
    def test_reference_is_not_a_promise_of_exact_conversion(self):
        r=self.client.get('/legacy');self.assertEqual(r.status_code,200);r.close()
    def test_rightel_sample(self):
        r=self.client.get('/api/studio/example/rightel')
        self.assertEqual(r.status_code,200);self.assertEqual(len(r.json['axes']),7);self.assertEqual(len(r.json['examples']),5)
    def test_build_real_rightel_if_source_available(self):
        source_path=ROOT/'.cache/proposals/Aron-Rightel-پروپوزال.docx'
        if not source_path.exists() or not (ROOT/'font/YekanBakh-Bold.ttf').exists():self.skipTest('source and licensed font not available')
        source=source_path.read_bytes();logo=(ROOT/'assets/rightel-mark-white.png').read_bytes()
        a=self.client.post('/api/studio/analyze',data={'source':(io.BytesIO(source),'source.docx')})
        self.assertEqual(a.status_code,200)
        plan=json.loads((ROOT/'plans/rightel-layout.json').read_text(encoding='utf-8'))
        r=self.client.post('/api/studio/build/docx',data={'source':(io.BytesIO(source),'source.docx'),'sha256':a.json['sha256'],'plan':json.dumps(plan),'logo':(io.BytesIO(logo),'logo.png')})
        self.assertEqual(r.status_code,200,r.get_data(as_text=True) if r.is_json else '')
        self.assertTrue(r.data.startswith(b'PK'))
    def test_build_real_mellat_if_source_available(self):
        sources=list((ROOT/'.cache/proposals').glob('*B120*'))
        if not sources or not (ROOT/'font/YekanBakh-Bold.ttf').exists():self.skipTest('source and licensed font not available')
        source=sources[0].read_bytes();logo=(ROOT/'assets/mellat-mark.png').read_bytes()
        a=self.client.post('/api/studio/analyze',data={'source':(io.BytesIO(source),'source.docx')})
        r=self.client.post('/api/studio/build/docx',data={'source':(io.BytesIO(source),'source.docx'),'sha256':a.json['sha256'],'plan':json.dumps(self.plan),'logo':(io.BytesIO(logo),'logo.png')})
        self.assertEqual(r.status_code,200,r.get_data(as_text=True) if r.is_json else '');self.assertTrue(r.data.startswith(b'PK'))

if __name__=='__main__':unittest.main()
