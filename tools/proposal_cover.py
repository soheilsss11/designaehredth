"""Populate the approved editable opening, without rebuilding its design.

The source's first two paragraphs and first one-cell table provide the cover
copy and metadata. A PNG mark must have a transparent background. Review the
mark visually: an alpha channel alone cannot detect an opaque white rectangle.
"""
import argparse
import io
import re
from pathlib import Path
from PIL import Image
from docx import Document
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parents[1]


def populate_cover(base, source, logo_path):
    if len(source.paragraphs) < 2 or len(source.tables) < 1 or len(source.tables[0].rows) != 1 or len(source.tables[0].columns) != 1:
        raise ValueError('Source needs two cover paragraphs and a one-cell metadata table; manual adaptation required')
    texts = [source.paragraphs[0].text, source.paragraphs[1].text, source.tables[0].cell(0, 0).text]
    return apply_cover(base, texts, logo_path)


def apply_cover(base, texts, logo_path):
    if len(texts) != 3 or any(not isinstance(text, str) or not text.strip() for text in texts):
        raise ValueError('Cover title, subtitle and metadata must be nonempty')
    logo_path = Path(logo_path)
    if logo_path.suffix.lower() != '.png':
        raise ValueError('Mark must be a transparent PNG')
    with Image.open(logo_path) as original:
        image = original.convert('RGBA')
    alpha = image.getchannel('A')
    if alpha.getextrema()[0] != 0 or not alpha.getbbox():
        raise ValueError('Mark must contain both transparent and visible pixels')
    image = image.crop(alpha.getbbox())
    body = base.element.body
    def shape(ident):
        found = body.xpath(f'.//*[@id="{ident}"]')
        if len(found) != 1:
            raise ValueError('Missing or duplicate approved template shape: ' + ident)
        return found[0]
    for ident, value in zip(('t7', 't8', 't1671'), texts):
        nodes = shape(ident).xpath('.//*[local-name()="t"]')
        if not nodes:
            raise ValueError('Template text missing: ' + ident)
        nodes[0].text = value
        for node in nodes[1:]:
            node.text = ''
    buf = io.BytesIO()
    image.save(buf, format='PNG')
    buf.seek(0)
    rid, _ = base.part.get_or_add_image(buf)
    logo = shape('pasargadLogo')
    logo.xpath('./*[local-name()="imagedata"]')[0].set(qn('r:id'), rid)
    # Fit in the original approved area; retain aspect ratio and centre point.
    width = min(154.55, 176.63 * image.width / image.height)
    height = width * image.height / image.width
    style = logo.get('style')
    for key, val in [('margin-left', 297.275-width/2), ('margin-top', 248.075-height/2), ('width', width), ('height', height)]:
        style = re.sub(r'(?:^|;)' + key + r':[^;]+', '', style).strip(';') + f';{key}:{val:.3f}pt'
    logo.set('style', style)
    used = {e.get(qn('r:id')) for e in body.xpath('.//*[local-name()="imagedata"]')}
    for rid, rel in list(base.part.rels.items()):
        if rel.reltype.endswith('/image') and rid not in used:
            base.part.drop_rel(rid)
    return base


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('source', type=Path)
    parser.add_argument('logo', type=Path)
    parser.add_argument('output', type=Path)
    args = parser.parse_args()
    base = Document(ROOT / 'pasargad-pages-1-3-v14.docx')
    populate_cover(base, Document(args.source), args.logo).save(args.output)
    print('Built the first three pages only; inspect the mark and layout before use.')


if __name__ == '__main__':
    main()
