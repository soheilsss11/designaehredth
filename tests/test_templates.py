import io
import unittest
from docx import Document
from docx.shared import Pt
from app import template_docx

class TemplateTests(unittest.TestCase):
    def make_document(self):
        doc = Document()
        doc.add_heading('Old title', 0)
        paragraph = doc.add_paragraph()
        run = paragraph.add_run('Old body')
        run.font.name = 'Arial'
        run.font.size = Pt(13)
        doc.add_heading('Old heading', 1)
        doc.add_paragraph('Old paragraph')
        out = io.BytesIO()
        doc.save(out)
        return out.getvalue()

    def test_extra_content_is_not_merged_and_reuses_styles(self):
        data = {'title': 'New title', 'subtitle': 'New subtitle', 'sections': [
            {'heading': 'Heading 1', 'body': 'Line 1\nLine 2'},
            {'heading': 'Heading 2', 'body': 'Body 2'},
        ]}
        doc = Document(template_docx(self.make_document(), data))
        self.assertEqual([p.text for p in doc.paragraphs], ['New title', 'New subtitle', 'Heading 1', 'Line 1\nLine 2', 'Heading 2', 'Body 2'])
        self.assertEqual(doc.paragraphs[4].style.name, 'Heading 1')
        self.assertEqual(doc.paragraphs[5].style.name, 'Normal')
        self.assertEqual(doc.paragraphs[1].runs[0].font.name, 'Arial')
        self.assertEqual(doc.paragraphs[1].runs[0].font.size.pt, 13)

    def test_extra_template_text_cleared(self):
        doc = Document(template_docx(self.make_document(), {'title':'Only title','subtitle':'','sections':[]}))
        self.assertEqual([p.text for p in doc.paragraphs], ['Only title','','',''])

if __name__ == '__main__': unittest.main()
