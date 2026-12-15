"""Coarse text-coverage audit; not a visual or semantic validation.

Usage: python tools/audit_ai_rebuild.py source.ai rebuilt.docx
"""
import argparse
from collections import Counter
import unicodedata
from zipfile import ZipFile

import fitz
from lxml import etree

NS = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
TRANSLATE = str.maketrans({'Ƽ':'ر','ƽ':'ر','ƭ':'ی','Ƹ':'ی','ƾ':'ز','Ʃ':'ت',
                           'Ʋ':'پ','ƿ':'ز','ǀ':'ژ','ƪ':'ث','ǁ':'ژ','ƨ':'پ',
                           'ي':'ی','ك':'ک','ۀ':'ه','ة':'ه','ى':'ی','ـ':'','\u200c':''})


def characters(text):
    normalized = unicodedata.normalize('NFKC', text.translate(TRANSLATE))
    return Counter(c for c in normalized if c.isalnum())


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('source')
    parser.add_argument('document')
    args = parser.parse_args()
    source = fitz.open(args.source)
    with ZipFile(args.document) as archive:
        invalid = archive.testzip()
        if invalid:
            raise ValueError(f'Invalid ZIP member: {invalid}')
        root = etree.fromstring(archive.read('word/document.xml'))
    pages = root.xpath('//w:body/w:p', namespaces=NS)
    if len(pages) != len(source):
        raise ValueError(f'Page paragraphs: {len(pages)}; source artboards: {len(source)}')
    checked, low = 0, []
    for index, (source_page, output_page) in enumerate(zip(source, pages), 1):
        a = characters(source_page.get_text())
        b = characters(' '.join(output_page.xpath('.//w:txbxContent//w:t/text()', namespaces=NS)))
        total = sum(a.values())
        if total < 15:
            continue
        checked += 1
        missing = sum((a-b).values())
        if missing / total > .06:
            low.append((index, total, missing))
    print(f'Artboards: {len(source)}; Word page paragraphs: {len(pages)}')
    print(f'Pages with >=15 source letters/digits checked: {checked}')
    print(f'Pages below 94% character-multiset coverage: {len(low)}')
    for page, total, missing in low:
        print(f'  page {page}: source {total}, unmatched {missing}')
    print('Warning: character counts do not verify order, accuracy, layout, rendering, or editability.')


if __name__ == '__main__':
    main()
