"""Check source text, table text and footnote text survive in a generated DOCX.

This verifies OOXML text preservation, not rendered visibility, table geometry,
or Word layout. It does not claim semantic equivalence for arbitrary sources.
"""
import argparse
from zipfile import ZipFile
from lxml import etree
from docx import Document

NS={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}

def note_text(path):
    with ZipFile(path) as z:
        if 'word/footnotes.xml' not in z.namelist(): return []
        root=etree.fromstring(z.read('word/footnotes.xml'))
        return [''.join(n.xpath('.//w:t/text()',namespaces=NS)) for n in root.xpath('//w:footnote[not(@w:type)]',namespaces=NS)]

def audit(source_path, output_path):
    source=Document(source_path);output=Document(output_path)
    text=''.join(output.element.body.xpath('.//w:t/text()'))
    missing=[i for i,p in enumerate(source.paragraphs) if p.text.strip() and p.text.replace('\n','') not in text]
    missing_tables=[]
    for i,t in enumerate(source.tables):
        for row in t.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    if p.text.strip() and p.text.replace('\n','') not in text: missing_tables.append(i)
    if missing or missing_tables: raise ValueError(f'Missing source paragraphs {missing}; missing table text {missing_tables}')
    if note_text(source_path)!=note_text(output_path): raise ValueError('Footnote text differs')
    a=len(source.element.body.xpath('.//w:footnoteReference'));b=len(output.element.body.xpath('.//w:footnoteReference'))
    if a!=b: raise ValueError(f'Footnote reference count differs: {a} versus {b}')
    return len([p for p in source.paragraphs if p.text.strip()]),len(source.tables),a

if __name__=='__main__':
    p=argparse.ArgumentParser(description=__doc__);p.add_argument('source');p.add_argument('output');a=p.parse_args()
    print('Source paragraphs, tables, footnote references verified:',*audit(a.source,a.output))
