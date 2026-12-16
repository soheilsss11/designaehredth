"""Approved cover plus v14 pages 2–3, with Pasargad metadata in page 2.

Usage: python tools/build_pasargad_first_three.py source-proposal.docx output.docx
"""
import sys
from copy import deepcopy
from pathlib import Path
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from docx.text.paragraph import Paragraph

root = Path(__file__).resolve().parents[1]
source = Document(sys.argv[1])
out = Document(root/'cover-pasargad-transparent-v2.docx')
ref = Document(root/'reference-rebuilt-ai-300-pages-v14.docx')
page2, page3 = (deepcopy(ref.paragraphs[i]._p) for i in (1,2))
shape = next(el for el in page2.xpath('.//*[local-name()="shape"]') if el.get('id') == 't1671')
textbox = shape.xpath('./*[local-name()="textbox"]/*[local-name()="txbxContent"]')[0]
for child in list(textbox): textbox.remove(child)
# Keep the metadata's source text as an editable paragraph, not a picture.
original = source.tables[0].cell(0,0).paragraphs[0]
node = deepcopy(original._p)
textbox.append(node)
p = Paragraph(node, out)
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before=Pt(0)
p.paragraph_format.space_after=Pt(0)
p.paragraph_format.line_spacing=1.0
ppr=p._p.get_or_add_pPr()
if ppr.find(qn('w:bidi')) is None: ppr.append(OxmlElement('w:bidi'))
for run in p.runs:
    run.font.name='IRANYekan';run.font.size=Pt(7);run.font.color.rgb=RGBColor.from_string('FFFFFF')
    rpr=run._r.get_or_add_rPr(); fonts=rpr.find(qn('w:rFonts'))
    for attr in ('ascii','hAnsi','eastAsia','cs'): fonts.set(qn('w:'+attr),'IRANYekan')
    if rpr.find(qn('w:rtl')) is None:rpr.append(OxmlElement('w:rtl'))
    sz=rpr.find(qn('w:szCs'))
    if sz is None:sz=OxmlElement('w:szCs');rpr.append(sz)
    sz.set(qn('w:val'),'14')
for page in (page2,page3):
    out.element.body.insert(len(out.element.body)-1,page)
out.core_properties.title='سه صفحه نخست پیشنهاد بانک پاسارگاد'
out.save(sys.argv[2])
