import re
import sys
import tempfile
import unittest
from pathlib import Path
from PIL import Image
from docx import Document

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'tools'))
from proposal_cover import populate_cover, apply_cover


class CoverTest(unittest.TestCase):
    def test_source_and_transparent_mark_keep_template(self):
        base = Document(ROOT / 'pasargad-pages-1-3-v14.docx')
        src = Document(); src.add_paragraph('عنوان جدید'); src.add_paragraph('سازمان جدید')
        src.add_table(rows=1, cols=1).cell(0, 0).text = 'اطلاعات جدید'
        populate_cover(base, src, ROOT / 'assets/mellat-mark.png')
        for ident, expected in [('t7','عنوان جدید'), ('t8','سازمان جدید'), ('t1671','اطلاعات جدید')]:
            nodes = base.element.body.xpath(f'.//*[@id="{ident}"]//*[local-name()="t"]')
            self.assertEqual(''.join(n.text or '' for n in nodes), expected)
        mark = base.element.body.xpath('.//*[@id="pasargadLogo"]')[0]
        self.assertIn('width:154.550pt', mark.get('style'))
        height = float(re.search(r'height:([0-9.]+)pt', mark.get('style')).group(1))
        image = Image.open(ROOT / 'assets/mellat-mark.png').convert('RGBA')
        box = image.getchannel('A').getbbox()
        self.assertAlmostEqual(height / 154.55, (box[3]-box[1]) / (box[2]-box[0]), places=4)
        self.assertEqual(len(base.paragraphs), 3)

    def test_reject_opaque_mark(self):
        with tempfile.TemporaryDirectory() as tmp:
            image = Path(tmp) / 'opaque.png'
            Image.new('RGB', (10, 10), 'white').save(image)
            with self.assertRaisesRegex(ValueError, 'transparent'):
                apply_cover(Document(ROOT / 'pasargad-pages-1-3-v14.docx'), ['a','b','c'], image)

if __name__ == '__main__': unittest.main()
