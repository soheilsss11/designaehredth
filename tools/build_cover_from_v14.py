"""Create only the Pasargad cover by reusing the exact v14 frame shapes.

Usage: python tools/build_cover_from_v14.py source-proposal.docx output.docx
"""
import re
import sys
from pathlib import Path
from docx import Document
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parents[1]
proposal = Document(sys.argv[1])
titles = [p.text for p in proposal.paragraphs if p.text.strip()][:2]
if len(titles) != 2:
    raise ValueError('The input needs two non-empty cover text paragraphs')
doc = Document(ROOT / 'reference-rebuilt-ai-300-pages-v14.docx')
body = doc.element.body
pages = doc.paragraphs
if len(pages) != 300:
    raise ValueError('The version 14 source no longer has the expected 300 page paragraphs')
for p in pages[1:]:
    body.remove(p._p)
cover = pages[0]._p

# Remove only the original portrait and the old third cover text. All five
# editable VML objects making the red background and white frame are untouched.
for pict in list(cover.xpath('.//w:pict')):
    if any(el.get('id') in ('im6', 't9') for el in pict):
        pict.getparent().remove(pict)

# The logo PNG retains its transparency. Explicitly match the shape fill to
# the cover red in case Word composites the image over its shape fill.
from docx.oxml import parse_xml
with open(ROOT / 'assets/pasargad-mark-cropped.png', 'rb') as image:
    rid, _ = doc.part.get_or_add_image(image)
logo = parse_xml(f'''<w:pict xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><v:rect id="pasargadLogo" style="position:absolute;margin-left:220.00pt;margin-top:159.76pt;width:154.55pt;height:176.63pt;z-index:6001;mso-position-horizontal-relative:page;mso-position-vertical-relative:page" fillcolor="#EF4050" stroked="f"><v:imagedata r:id="{rid}" o:title="نشان بانک پاسارگاد"/></v:rect></w:pict>''')
cover.xpath('./w:r')[0].append(logo)

for shape_id, text in zip(('t7', 't8'), titles):
    shape = next(el for el in cover.xpath('.//*[local-name()="shape"]') if el.get('id') == shape_id)
    text_el = next(shape.iter(qn('w:t')))
    text_el.text = text
    # Longer replacement copy needs more width but remains centred in the
    # original position; source font, color and weight are retained.
    style = shape.get('style')
    style = re.sub(r'margin-left:[^;]+', 'margin-left:105.00pt', style)
    style = re.sub(r'width:[^;]+', 'width:385.00pt', style)
    shape.set('style', style)
    next(shape.iter(qn('w:jc'))).set(qn('w:val'), 'center')
    if shape_id == 't8':
        # The bank name is much longer than the reference person's name. Fit
        # it on one line instead of allowing it to overflow into a third line.
        for tag in ('sz', 'szCs'):
            next(shape.iter(qn('w:' + tag))).set(qn('w:val'), '32')
        next(shape.iter(qn('w:spacing'))).set(qn('w:line'), '400')
    textbox = shape.xpath('./*[local-name()="textbox"]')[0]
    textbox.set('style', textbox.get('style').replace('mso-fit-shape-to-text:t','mso-fit-shape-to-text:f'))

# Remove image relationships not used by the cover, so the old portrait and
# unrelated pages are not embedded in the new one-page file.
used = {el.get(qn('r:id')) for el in cover.xpath('.//*[local-name()="imagedata"]')}
used.update(el.get(qn('r:id')) for el in cover.xpath('.//*[local-name()="image"]'))
for rel_id, relationship in list(doc.part.rels.items()):
    if relationship.reltype.endswith('/image') and rel_id not in used:
        doc.part.drop_rel(rel_id)
doc.core_properties.title = 'صفحه اول پیشنهاد بانک پاسارگاد — قالب نسخه ۱۴'
doc.save(sys.argv[2])
