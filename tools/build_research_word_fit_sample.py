#!/usr/bin/env python3
"""Create a Word-only fit experiment for three reported problem tables.

Requires the previously built research-report-rounded.docx. This is a sample,
not a replacement for the report: Word rendering needs user confirmation before
applying it to every table. LibreOffice does not honor VML vertical anchoring
in the same way, so its PDF output is not evidence of Word behavior.
"""
from copy import deepcopy
from pathlib import Path
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / 'research-report-rounded.docx'
OUTPUT = ROOT / 'research-report-word-fit-test.docx'
INDICES = (4, 9, 61)  # source tables 5, 10 and 62 from the Word screenshots

def main():
    doc = Document(SOURCE)
    tables = [deepcopy(doc.tables[i]._tbl) for i in INDICES]
    body = doc.element.body
    for element in list(body):
        if element.tag != qn('w:sectPr'):
            body.remove(element)
    for index, table in zip(INDICES, tables):
        p = OxmlElement('w:p'); run = OxmlElement('w:r'); text = OxmlElement('w:t')
        text.text = f'Table {index + 1}'; run.append(text); p.append(run)
        body.insert(len(body) - 1, p)
        for shape in table.xpath('.//*[local-name()="roundrect" and starts-with(@id,"reportCell")]'):
            shape.set('style', shape.get('style').replace('v-text-anchor:top', 'v-text-anchor:middle'))
            textbox = shape.xpath('./*[local-name()="textbox"]')[0]
            textbox.set('style', textbox.get('style').replace('mso-fit-shape-to-text:f', 'mso-fit-shape-to-text:t'))
            for spacing in shape.xpath('.//*[local-name()="pPr"]/*[local-name()="spacing"]'):
                spacing.set(qn('w:before'), '0')
        body.insert(len(body) - 1, table)
    doc.save(OUTPUT)

if __name__ == '__main__':
    main()
