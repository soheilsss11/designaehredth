"""Style the supplied Pasargad proposal without rewriting its content.

Usage: python tools/format_proposal_sample.py input.docx output.docx
"""
import re
import sys
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

SOURCE, OUTPUT = sys.argv[1:3]
doc = Document(SOURCE)
sec = doc.sections[0]
sec.page_width = sec.page_height = Pt(595.276)
sec.left_margin = sec.right_margin = Pt(88)
sec.top_margin = Pt(76)
sec.bottom_margin = Pt(66)
sec.header_distance = Pt(20)
sec.footer_distance = Pt(30)
FONT = 'IRANYekan'
RED = 'EF4050'


def run_style(run, size, bold=False, color='333333', rtl=True):
    run.font.name = FONT
    rpr = run._element.get_or_add_rPr()
    fonts = rpr.rFonts
    if fonts is None:
        fonts = OxmlElement('w:rFonts'); rpr.insert(0, fonts)
    for key in ('ascii', 'hAnsi', 'eastAsia', 'cs'):
        fonts.set(qn('w:' + key), FONT)
    fonts.set(qn('w:hint'), 'cs')
    run.font.size = Pt(size)
    szcs = rpr.find(qn('w:szCs'))
    if szcs is None:
        szcs = OxmlElement('w:szCs'); rpr.append(szcs)
    szcs.set(qn('w:val'), str(round(size * 2)))
    run.bold = bool(bold)
    bcs = rpr.find(qn('w:bCs'))
    if bcs is None:
        bcs = OxmlElement('w:bCs'); rpr.append(bcs)
    bcs.set(qn('w:val'), '1' if bold else '0')
    run.font.color.rgb = RGBColor.from_string(color)
    if rtl:
        if rpr.find(qn('w:rtl')) is None: rpr.append(OxmlElement('w:rtl'))
        if rpr.find(qn('w:cs')) is None: rpr.append(OxmlElement('w:cs'))


def paragraph_style(p, *, align, before=0, after=0, line=1.4, keep=False):
    ppr = p._p.get_or_add_pPr()
    bidi = ppr.find(qn('w:bidi'))
    if bidi is None: ppr.append(OxmlElement('w:bidi'))
    p.alignment = align
    pf = p.paragraph_format
    pf.space_before, pf.space_after = Pt(before), Pt(after)
    pf.line_spacing = line
    pf.keep_with_next = bool(keep)
    pf.widow_control = True
    pf.left_indent = pf.right_indent = Pt(0)
    pf.first_line_indent = Pt(0)


# Use editable Word shapes for the cover, not an image or a page screenshot.
# White rounded frame and masks approximate the source frame geometry.
NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"'
def shape(tag, x, y, width, height, fill, z, extra=''):
    style = (f'position:absolute;margin-left:{x}pt;margin-top:{y}pt;'
             f'width:{width}pt;height:{height}pt;z-index:{z};'
             'mso-position-horizontal-relative:page;mso-position-vertical-relative:page')
    return parse_xml(f'<w:pict {NS}><v:{tag} id="proposalCover{z}" style="{style}" '
                     f'fillcolor="#{fill}" stroked="f" {extra}/></w:pict>')

cover = doc.paragraphs[:2]
first_run = cover[0].add_run()
for s in [
    shape('rect', 0, 0, 595.276, 595.276, RED, -20),
    shape('roundrect', 94, 91, 407, 407, 'FFFFFF', -19, 'arcsize="50%"'),
    shape('roundrect', 115, 112, 365, 365, RED, -18, 'arcsize="42%"'),
    shape('rect', 430, 85, 80, 77, RED, -17),
    shape('oval', 410, 91, 21, 21, 'FFFFFF', -16),
    shape('oval', 480, 159, 21, 21, 'FFFFFF', -15),
    shape('rect', 480, 169, 21, 15, 'FFFFFF', -14),
    shape('oval', 456, 95, 42, 42, 'FFFFFF', -13),
]:
    first_run._r.append(s)

for index, p in enumerate(cover):
    paragraph_style(p, align=WD_ALIGN_PARAGRAPH.CENTER, before=202 if index == 0 else 3, after=4, line=1.25, keep=True)
    for run in p.runs: run_style(run, 18 if index == 0 else 16, True, 'FFFFFF')

# Keep both tables and their exact text but remove inherited dark/grey boxes
# from the source document. Fit them within the square page's text area.
def prepare_table(table, background):
    table.autofit = False
    for grid in table._element.tblGrid.gridCol_lst:
        grid.set(qn('w:w'), str(400 * 20))
    for row in table.rows:
        for cell in row.cells:
            cell.width = Pt(400)
            tcpr = cell._tc.get_or_add_tcPr()
            for tag in ('shd', 'tcBorders'):
                for element in tcpr.findall(qn('w:' + tag)):
                    tcpr.remove(element)
            if background:
                shade = OxmlElement('w:shd')
                shade.set(qn('w:val'), 'clear')
                shade.set(qn('w:fill'), background)
                tcpr.append(shade)

# The first table contains cover metadata. Keep its content verbatim.
prepare_table(doc.tables[0], None)
for row in doc.tables[0].rows:
    for cell in row.cells:
        for p in cell.paragraphs:
            paragraph_style(p, align=WD_ALIGN_PARAGRAPH.CENTER, before=5, line=1.2)
            for run in p.runs: run_style(run, 9, False, 'FFFFFF')

# The first content paragraph follows the table and begins on a fresh page.
body = doc.element.body
first_table = doc.tables[0]._element
next_node = first_table.getnext()
while next_node is not None and next_node.tag != qn('w:p'):
    next_node = next_node.getnext()
if next_node is not None:
    ppr = next_node.get_or_add_pPr()
    if ppr.find(qn('w:pageBreakBefore')) is None: ppr.append(OxmlElement('w:pageBreakBefore'))

for p in doc.paragraphs[2:]:
    text = p.text.strip()
    if not text: continue
    main = bool(re.match(r'^[۰-۹0-9]+\.\s', text) and any(r.bold and r.font.size and r.font.size.pt >= 13 for r in p.runs))
    heading = main or (len(text) <= 85 and (any(r.bold for r in p.runs) or re.match(r'^[الفبجدهو]\.', text) or text.startswith(('مروری کلان:', 'گام بعدی'))))
    bullet = p.style.name.startswith('List')
    paragraph_style(p, align=WD_ALIGN_PARAGRAPH.LEFT if heading else WD_ALIGN_PARAGRAPH.JUSTIFY,
                    before=12 if main else 7 if heading else 0, after=8 if heading else 7,
                    line=1.35 if heading else 1.5, keep=heading)
    for run in p.runs:
        run_style(run, 15 if main else 12 if heading else 10, heading,
                  RED if main else '333333')
    if bullet:
        p.paragraph_format.right_indent = Pt(14)
        p.paragraph_format.first_line_indent = Pt(0)

# Keep the closing contact table, including both of its original lines.
for table in doc.tables[1:]:
    prepare_table(table, 'FFFFFF')
    for row in table.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                paragraph_style(p, align=WD_ALIGN_PARAGRAPH.LEFT, before=4, after=4)
                for run in p.runs: run_style(run, 9, False, '555555')

# Replace the original static page count with an updating page field.
sec.different_first_page_header_footer = True
footer = sec.footer
fp = footer.paragraphs[0]
fp.clear()
paragraph_style(fp, align=WD_ALIGN_PARAGRAPH.LEFT, line=1)
number = fp.add_run()
run_style(number, 9, False, RED)
fld = OxmlElement('w:fldSimple'); fld.set(qn('w:instr'), 'PAGE'); number._r.addnext(fld)

doc.core_properties.title = 'پیشنهاد هم‌مسیری و ساخت اعتبار پایدار — بانک پاسارگاد'
doc.save(OUTPUT)

# python-docx does not expose footnotes; format their existing text runs in
# place while retaining note IDs, note references, and every original word.
from zipfile import ZipFile
from pathlib import Path
from tempfile import NamedTemporaryFile
from lxml import etree

path = Path(OUTPUT)
with NamedTemporaryFile(dir=path.parent, suffix='.docx', delete=False) as tmp:
    temp_path = Path(tmp.name)
try:
    with ZipFile(path) as original, ZipFile(temp_path, 'w') as result:
        for entry in original.infolist():
            data = original.read(entry.filename)
            if entry.filename == 'word/footnotes.xml':
                root = etree.fromstring(data)
                ns = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
                for note in root.xpath('//w:footnote[not(@w:type)]', namespaces=ns):
                    for element in note.xpath('.//w:r[.//w:t]', namespaces=ns):
                        rpr = element.find(qn('w:rPr'))
                        if rpr is None:
                            rpr = OxmlElement('w:rPr'); element.insert(0, rpr)
                        fonts = rpr.find(qn('w:rFonts'))
                        if fonts is None:
                            fonts = OxmlElement('w:rFonts'); rpr.insert(0, fonts)
                        for key in ('ascii', 'hAnsi', 'eastAsia', 'cs'):
                            fonts.set(qn('w:' + key), FONT)
                        for tag in ('sz', 'szCs'):
                            size = rpr.find(qn('w:' + tag))
                            if size is None:
                                size = OxmlElement('w:' + tag); rpr.append(size)
                            size.set(qn('w:val'), '18')
                data = etree.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)
            result.writestr(entry, data)
    temp_path.replace(path)
finally:
    if temp_path.exists(): temp_path.unlink()
