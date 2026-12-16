"""Ensure the approved reference frame is retained, not redrawn."""
import unittest
from pathlib import Path
from io import BytesIO
import re
from zipfile import ZipFile
from lxml import etree
from PIL import Image

ROOT = Path(__file__).resolve().parents[1]
NS = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
      'v': 'urn:schemas-microsoft-com:vml'}


class CoverV14Tests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        with ZipFile(ROOT / 'reference-rebuilt-ai-300-pages-v14.docx') as archive:
            cls.original = etree.fromstring(archive.read('word/document.xml'))
        with ZipFile(ROOT / 'cover-pasargad-v14.docx') as archive:
            assert archive.testzip() is None
            cls.cover = etree.fromstring(archive.read('word/document.xml'))
            cls.media = [name for name in archive.namelist() if name.startswith('word/media/')]
            cls.media_bytes = archive.read(cls.media[0]) if len(cls.media) == 1 else None

    def test_exact_original_frame_elements(self):
        for shape_id in ('s1', 's2', 's3', 's4', 's5'):
            with self.subTest(shape_id=shape_id):
                before = self.original.xpath(f'//*[@id="{shape_id}"]')[0]
                after = self.cover.xpath(f'//*[@id="{shape_id}"]')[0]
                self.assertEqual(etree.tostring(before, method='c14n', exclusive=True),
                                 etree.tostring(after, method='c14n', exclusive=True))

    def test_one_page_and_correct_cover_copy(self):
        self.assertEqual(len(self.cover.xpath('//w:body/w:p', namespaces=NS)), 1)
        self.assertEqual(self.cover.xpath('//w:txbxContent//w:t/text()', namespaces=NS), [
            'پیشنهاد هم\u200cمسیری و ساخت اعتبار پایدار',
            'آژانس روابط عمومی آرون و بانک پاسارگاد',
        ])
        self.assertEqual(len(self.media), 1)
        self.assertEqual(len(self.cover.xpath('//*[@id="pasargadLogo"]')), 1)
        self.assertFalse(self.cover.xpath('//*[@id="im6" or @id="t9"]'))

    def test_transparency_and_proportions(self):
        source = Image.open(ROOT / 'assets/pasargad-mark.png').convert('RGBA')
        logo = Image.open(BytesIO(self.media_bytes)).convert('RGBA')
        expected = source.crop(source.getchannel('A').getbbox())
        self.assertEqual(logo.size, expected.size)
        self.assertEqual(logo.tobytes(), expected.tobytes())
        self.assertEqual(logo.getpixel((0, 0))[3], 0)
        shape = self.cover.xpath('//*[@id="pasargadLogo"]')[0]
        self.assertEqual(shape.get('fillcolor'), '#EF4050')
        style = shape.get('style')
        width = float(re.search(r'(?:^|;)width:([\d.]+)pt', style).group(1))
        height = float(re.search(r'(?:^|;)height:([\d.]+)pt', style).group(1))
        self.assertAlmostEqual(width / height, logo.width / logo.height, places=3)



if __name__ == '__main__':
    unittest.main()
