"""Structural checks for the 300-artboard Illustrator reconstruction."""
from pathlib import Path
import unittest
from zipfile import ZipFile
from lxml import etree

PATH = Path(__file__).resolve().parents[1] / 'reference-rebuilt-ai-300-pages-v16.docx'
NS = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
      'v': 'urn:schemas-microsoft-com:vml'}


class AIRebuildTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        with ZipFile(PATH) as archive:
            if archive.testzip() is not None:
                raise AssertionError('Invalid DOCX archive')
            root = etree.fromstring(archive.read('word/document.xml'))
        cls.pages = root.xpath('//w:body/w:p', namespaces=NS)
        cls.root = root

    def page_text(self, number):
        return ' '.join(self.pages[number - 1].xpath('.//w:txbxContent//w:t/text()', namespaces=NS))

    def test_all_artboards_and_editable_shapes(self):
        self.assertEqual(len(self.pages), 300)
        self.assertGreater(len(self.root.xpath('//v:shape|//v:oval|//v:rect', namespaces=NS)), 6000)

    def test_cover_uses_editable_frame_and_centered_titles(self):
        page = self.pages[0]
        frame = page.xpath('.//*[@id and starts-with(@id,"coverFrame")]', namespaces=NS)
        self.assertEqual(len(frame), 7)
        textboxes = page.xpath('.//v:shape[v:textbox]', namespaces=NS)
        titles = [box for box in textboxes if 'سند راهبردی' in ''.join(box.xpath('.//w:t/text()', namespaces=NS))]
        self.assertEqual(len(titles), 1)
        self.assertEqual(titles[0].xpath('.//w:jc/@w:val', namespaces=NS), ['center'])

    def test_original_paragraphs_and_mixed_direction_order(self):
        self.assertIn('پایان\u200cنامه کارشناسی ارشد سال ۱۳۸۹', self.page_text(18))
        self.assertIn('لینکدین با نام Hamed Faridnasr، شبکه', self.page_text(21))
        self.assertIn('در ثبت\u200cهای مبنای ممیزی', self.page_text(22))
        self.assertIn('سه موضوع نخست، حدود ۶۱ درصد', self.page_text(24))

    def test_mixed_size_table_columns_are_independent(self):
        for page, label, size in [
            (43, 'پاسخ برنامه برند', '18'),
            (43, 'تحلیل مسئله‌محور همراه با حدود کاربرد', '16'),
            (81, 'مدل کسب‌وکار و توسعه فرصت', '18'),
            (81, '٪۳۵', '16'),
            (101, 'گسترش ارتباط تخصصی', '18'),
            (101, 'تداوم گفت‌وگو و اقدام مشترک', '16'),
            (215, 'اختلاط نقش سیاسی و اقتصادی', '18'),
            (215, 'معرفی با عنوان نامتناسب', '16'),
        ]:
            with self.subTest(page=page, label=label):
                shapes = self.pages[page - 1].xpath('.//v:shape[v:textbox]|.//v:oval[v:textbox]', namespaces=NS)
                matches = [shape for shape in shapes if ''.join(shape.xpath('.//w:t/text()', namespaces=NS)) == label]
                self.assertTrue(matches)
                self.assertTrue(any(shape.xpath('.//w:szCs/@w:val', namespaces=NS) == [size] for shape in matches))

    def test_native_quotes_and_extra_content(self):
        self.assertIn('«توسعه فرصت\u200cهای سرمایه\u200cگذاری و کسب\u200cوکار در هوش مصنوعی با نگاه سازمانی.»', self.page_text(13))
        self.assertIn('برنامه سال بعد', self.page_text(264))
        self.assertIn('تعهد آرون', self.page_text(295))


if __name__ == '__main__':
    unittest.main()
