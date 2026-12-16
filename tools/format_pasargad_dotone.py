"""Make a Pasargad proposal using individual editable Word layout elements.

Usage: python tools/format_pasargad_dotone.py input.docx output.docx
The supplied source DOCX is preserved as the package base so footnotes survive.
"""
import re
import sys
from copy import deepcopy
from pathlib import Path
from xml.sax.saxutils import escape

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from docx.text.paragraph import Paragraph
from docx.table import Table

SOURCE, OUTPUT = sys.argv[1:3]
ROOT = Path(__file__).resolve().parents[1]
FONT, RED = 'IRANYekan', 'EF4050'
WNS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
source = Document(SOURCE)
original = []
for el in source.element.body:
    if el.tag == qn('w:p'):
        p = Paragraph(el, source)
        if p.text.strip(): original.append(('p', deepcopy(el), p.text, p.style.name,
                                             any(r.bold and r.font.size and r.font.size.pt >= 13 for r in p.runs)))
    elif el.tag == qn('w:tbl'):
        original.append(('table', deepcopy(el), '', '', False))

# Base document retains original footnotes and relationship IDs.
doc = Document(SOURCE)
body = doc.element.body
for child in list(body):
    if child.tag != qn('w:sectPr'): body.remove(child)
sec = doc.sections[0]
sec.page_width = sec.page_height = Pt(595.276)
sec.top_margin = Pt(75); sec.bottom_margin = Pt(60)
sec.left_margin = sec.right_margin = Pt(86)
sec.different_first_page_header_footer = True
for section_footer in (sec.footer, sec.first_page_footer):
    for p in section_footer.paragraphs: p.clear()


def configure_paragraph(p, size=9, color='333333', bold=False, align='both', before=0, after=6, keep=False):
    ppr = p._p.get_or_add_pPr()
    if ppr.find(qn('w:bidi')) is None: ppr.append(OxmlElement('w:bidi'))
    p.alignment = {'both':WD_ALIGN_PARAGRAPH.JUSTIFY, 'right':WD_ALIGN_PARAGRAPH.LEFT,
                   'center':WD_ALIGN_PARAGRAPH.CENTER}[align]
    f = p.paragraph_format
    f.space_before = Pt(before); f.space_after = Pt(after); f.line_spacing = 1.5
    f.left_indent = f.right_indent = Pt(0); f.first_line_indent = Pt(0)
    f.keep_with_next = bool(keep); f.widow_control = True
    f.page_break_before = False
    for run in p.runs:
        rpr = run._r.get_or_add_rPr()
        fonts = rpr.rFonts
        if fonts is None: fonts = OxmlElement('w:rFonts'); rpr.insert(0, fonts)
        for attr in ('ascii', 'hAnsi', 'eastAsia', 'cs'): fonts.set(qn('w:' + attr), FONT)
        run.font.size = Pt(size); run.bold = bool(bold); run.font.color.rgb = RGBColor.from_string(color)
        for tag, val in (('szCs', str(round(size * 2))), ('bCs', '1' if bold else '0')):
            el = rpr.find(qn('w:' + tag))
            if el is None: el = OxmlElement('w:' + tag); rpr.append(el)
            el.set(qn('w:val'), val)
        for tag in ('rtl', 'cs'):
            if rpr.find(qn('w:' + tag)) is None: rpr.append(OxmlElement('w:' + tag))
    return p


def append_original(item, size=9, color='333333', bold=False, align='both', before=0, after=6, keep=False):
    element = deepcopy(item[1]); body.insert(len(body)-1, element)
    p = Paragraph(element, doc)
    return configure_paragraph(p, size, color, bold, align, before, after, keep)


def image_shape(path, x, y, w, h, index):
    with open(ROOT / path, 'rb') as file:
        rid, _ = doc.part.get_or_add_image(file)
    return f'<w:pict {WNS}><v:rect id="image{index}" style="{css(x,y,w,h,index)}" stroked="f"><v:imagedata r:id="{rid}" o:title=""/></v:rect></w:pict>'


def css(x, y, w, h, z):
    return (f'position:absolute;margin-left:{x}pt;margin-top:{y}pt;width:{w}pt;height:{h}pt;'
            f'z-index:{z};mso-position-horizontal-relative:page;mso-position-vertical-relative:page')


def rect(tag, x,y,w,h, color, z=2, *, stroke=None, extra=''):
    stroke_attrs = f'strokecolor="#{stroke}" strokeweight="0.7pt"' if stroke else ''
    return f'<w:pict {WNS}><v:{tag} id="shape{z}_{str(x).replace(".","_")}_{str(y).replace(".","_")}" style="{css(x,y,w,h,z)}" fillcolor="#{color}" filled="{"f" if stroke else "t"}" stroked="{"t" if stroke else "f"}" {stroke_attrs} {extra}/></w:pict>'



def text_shape(text,x,y,w,h,size,color='333333',z=20,align='center',bold=False):
    return f'''<w:pict {WNS}><v:shape id="text{z}_{int(x)}_{int(y)}" type="#_x0000_t202" style="{css(x,y,w,h,z)};v-text-anchor:middle" filled="f" stroked="f"><v:textbox inset="0,0,0,0" style="mso-fit-shape-to-text:f;direction:rtl;mso-direction-alt:rtl"><w:txbxContent><w:p><w:pPr><w:bidi/><w:jc w:val="{align}"/><w:spacing w:after="0"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="{FONT}" w:hAnsi="{FONT}" w:cs="{FONT}"/><w:sz w:val="{round(size*2)}"/><w:szCs w:val="{round(size*2)}"/><w:color w:val="{color}"/><w:rtl/><w:cs/>{'<w:b/><w:bCs/>' if bold else ''}</w:rPr><w:t xml:space="preserve">{escape(text)}</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict>'''


def page_anchor(first=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(0); p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.line_spacing = Pt(1)
    if not first: p.paragraph_format.page_break_before = True
    run = p.add_run(); run.font.size = Pt(1)
    if first:
        run._r.append(parse_xml(f'<w:pict {WNS}><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype></w:pict>'))
    return run


def paint(run, shapes):
    for shape in shapes: run._r.append(parse_xml(shape))


def background(run, color=RED): paint(run,[rect('rect',0,0,595.276,595.276,color,-20)])


def persian(n): return str(n).translate(str.maketrans('0123456789','۰۱۲۳۴۵۶۷۸۹'))


def number(run, n, right=False, inverted=False):
    x = 539 if right else 31
    color = 'FFFFFF' if inverted else RED
    fg = RED if inverted else 'FFFFFF'
    paint(run, [rect('oval',x,546,27,27,color,10), text_shape(persian(n),x,549,27,21,9.5,fg,11)])


def page_title(run, title, footnote=False):
    shapes=[rect('oval',503,90,18,18,RED,10), text_shape(title,150,87,346,26,12.5,RED,11,'left',True),
               rect('rect',142,98,175,.7,RED,8), rect('rect',142,98,.7,85,RED,8),
              ]
    if not footnote:
        shapes.extend([rect('rect',0,482,455,.7,RED,8), rect('rect',455,418,.7,64,RED,8)])
    paint(run, shapes)


def add_table(item):
    element=deepcopy(item[1]);body.insert(len(body)-1,element);table=Table(element,doc)
    table.autofit=False
    for grid in table._element.tblGrid.gridCol_lst:grid.set(qn('w:w'),str(400*20))
    for row in table.rows:
        for cell in row.cells:
            cell.width=Pt(400); pr=cell._tc.get_or_add_tcPr()
            for tag in ('shd','tcBorders'):
                for el in pr.findall(qn('w:'+tag)):pr.remove(el)
            for p in cell.paragraphs:configure_paragraph(p,9,'FFFFFF',False,'center',0,0)
    return table

# Split original paragraphs into the four meaningful reference sections.
paras=[item for item in original if item[0]=='p']
cover1,cover2=paras[:2]
metadata=next(item for item in original if item[0]=='table')
closing=[item for item in original if item[0]=='table'][-1]
sections=[('مروری کلان',[])]
for item in paras[2:]:
    if item[4] and re.match(r'^[۱۱۲۳۴۵۶۷۸۹0-9]+\.',item[2]):
        label = re.sub(r'^[۰-۹0-9]+\.\s*','',item[2]).split(':')[0]
        sections.append((label,[]))
    sections[-1][1].append(item)

# Fit variable-length content to pages; never truncate a paragraph.
def is_heading(item):
    text=item[2]
    return bool(len(text)<90 and (item[4] or re.match(r'^[الفبجدهو]\.\s',text)
                or re.match(r'^[۰-۹0-9]+\.\s',text)
                or text in ('الگوهای جهانی','هارمونی پیشنهادی آرون','گام بعدی')
                or text.startswith('مروری کلان:')))

def partition(items):
    groups=[]; current=[]; cost=0
    for item in items:
        units=len(item[2])+65
        if current and cost+units>1050:
            # A heading must not end a page without the paragraph after it.
            if is_heading(current[-1]):
                if len(current)>1:
                    heading=current.pop();groups.append(current)
                    current=[heading];cost=len(heading[2])+65
            else:
                groups.append(current);current=[];cost=0
        current.append(item);cost+=units
    if current:groups.append(current)
    return groups

groups=[partition(items) for _,items in sections]
starts=[]; n=1
for gr in groups:
    starts.append(n); n+=1+len(gr)

# 1. Cover, with source title, bank identity and separate editable frame.
a=page_anchor(True);background(a)
# Reconstruct the rounded white frame as independent Word shapes so it stays
# editable and displays in both Word and LibreOffice. The bank mark is a
# separate transparent image, positioned at the centre of the reference frame.
paint(a,[rect('roundrect',94,91,407,407,'FFFFFF',-19,extra='arcsize="50%"'),
         rect('roundrect',115,112,365,365,RED,-18,extra='arcsize="42%"'),
         rect('rect',430,85,80,77,RED,-17),rect('oval',410,91,21,21,'FFFFFF',-16),
         rect('oval',480,159,21,21,'FFFFFF',-15),rect('rect',480,169,21,15,'FFFFFF',-14),
         rect('oval',456,95,42,42,'FFFFFF',-13),
         image_shape('assets/pasargad-mark-transparent.png',228,160,139,171,4)])
append_original(cover1,13.0,'FFFFFF',True,'center',before=279,after=2,keep=True)
append_original(cover2,15.0,'FFFFFF',True,'center',before=0,after=0)

# 2. Gray introduction page: source metadata, no rewritten source text.
a=page_anchor();background(a,'5A5A5A')
paint(a,[rect('oval',522,517,13,13,'FFFFFF',5)])
p=doc.add_paragraph();p.paragraph_format.space_before=Pt(401);p.paragraph_format.space_after=Pt(0);p.paragraph_format.line_spacing=Pt(1)
add_table(metadata)

# 3. Isolated logo asset, not a screenshot of the full page.
a=page_anchor();background(a);paint(a,[image_shape('assets/aroun-square-mark.png',219,221,159,159,4)])

# 4. Agency introduction follows the reference. Its text is separate from the
# unmodified Pasargad proposal and is shown as editable Word paragraphs.
a=page_anchor();background(a);paint(a,[image_shape('assets/aroun-round-mark.png',411,157,92,92,4),rect('rect',88,526,412,.6,'FFFFFF',4)])
intro=[
 'درباره آرون',
 'آرون یک آژانس PR (روابط عمومی) تمام خدمت است که با بهره‌گیری از مجموعه‌ای از استراتژی‌ها و تاکتیک‌ها، هدف خود را بر پایه ایجاد اعتماد پایدار و ساختن تصویری معتبر و اثرگذار از برندهای شخصی و سازمانی بنا نهاده است.',
 'ما با اتکا به پژوهش‌های عمیق و روایت‌پردازی هنرمندانه، به برندهایی که در مسیر شکل‌دهی، تثبیت یا تحول گام برمی‌دارند، کمک می‌کنیم تا حضور عمومی خود را آگاهانه، منسجم و معتبر بسازند.',
 'رویکرد آرون، تلفیقی از تحلیل دقیق واقعیت، طراحی پیام منسجم و در نهایت اجرای خلاقانه است تا هر کنش ارتباطی، گامی در جهت ایجاد و تثبیت اعتبار و نفوذ پایدار در ذهن عموم باشد.'
]
for i,text in enumerate(intro):
    p=doc.add_paragraph(text);p.paragraph_format.right_indent=Pt(112)
    configure_paragraph(p,14 if i==0 else 8.5,'FFFFFF',i==0,'right' if i==0 else 'both',before=75 if i==0 else 0,after=5,keep=i==0)
    p.paragraph_format.right_indent=Pt(0); p.paragraph_format.left_indent=Pt(112)

# 5. Contents and its page numbers are built from the actual page plan.
a=page_anchor();background(a)
paint(a,[rect('oval',440,170,37,37,'FFFFFF',4),text_shape('مسیر پیش رو',150,166,276,43,25,'FFFFFF',5,'left',True),
         rect('rect',114,235,315,.7,'FFFFFF',4),rect('rect',448,235,18,.7,'FFFFFF',4),
         text_shape('عنوان',360,217,68,15,7,'FFFFFF',5,'left'),text_shape('صفحه',443,217,25,15,7,'FFFFFF',5)])
for i,((label,_), start) in enumerate(zip(sections,starts)):
    y=252+i*44
    paint(a,[rect('oval',451,y,13,13,'FFFFFF',7),text_shape(persian(start),450,y,14,13,7,RED,9),text_shape(label,100,y-3,329,23,12,'FFFFFF',8,'left',True)])

# Section pages and white content pages, with individually selectable shapes.
for (label, _), source_groups, start in zip(sections, groups, starts):
    a=page_anchor();background(a);number(a,start,True,True)
    paint(a,[rect('oval',347,278,37,37,'FFFFFF',4),text_shape(label,90,268,248,55,24,'FFFFFF',5,'left',True)])
    for j,group in enumerate(source_groups):
        a=page_anchor();number(a,start+j+1)
        short_subheading = (len(group)==1 and bool(re.match(r'^[الفبجدهو]\.\s',group[0][2])) and len(group[0][2])<90)
        if short_subheading:
            # Reference uses a red heading band and a horizontal rule on
            # standalone sub-section title pages.
            paint(a,[rect('roundrect',321,205,290,58,RED,5,extra='arcsize="60%"'),
                     rect('rect',0,361,430,.7,RED,5),rect('oval',422,352,18,18,RED,6)])
            append_original(group[0],22,'555555',True,'right',before=190,after=0)
            continue
        has_note = any(item[1].xpath('.//w:footnoteReference') for item in group)
        page_title(a,label,has_note)
        graphic_page = label == 'بررسی وضعیت فعلی' and j == 0
        if graphic_page:
            # An editable door-like illustration, modelled after the line art
            # at the opening of the reference's situation review.
            paint(a,[rect('roundrect',132,166,326,152,'FFFFFF',5,stroke=RED,extra='arcsize="20%"'),
                     rect('rect',194,179,.8,125,RED,7),rect('rect',328,179,.8,125,RED,7),
                     rect('rect',243,244,5,5,RED,7),rect('rect',275,244,5,5,RED,7),
                     rect('oval',124,309,18,18,RED,7)])
        spacer=doc.add_paragraph();spacer.paragraph_format.space_after=Pt(0);spacer.paragraph_format.space_before=Pt(238 if graphic_page else 100);spacer.paragraph_format.line_spacing=Pt(1)
        for item in group:
            text=item[2]
            heading=is_heading(item)
            p=append_original(item, 11 if heading else 8.5, RED if heading else '3E3E3E', heading,'right' if heading else 'both',before=4 if heading else 0,after=6,keep=heading)
            if item[3].startswith('List'):p.paragraph_format.right_indent=Pt(14)

# The original closing table is retained as editable text, with its original
# wording. Use normal white instead of its unrelated old navy styling.
last=doc.add_paragraph();last.paragraph_format.space_before=Pt(4)
t=add_table(closing)
for row in t.rows:
    for cell in row.cells:
        for p in cell.paragraphs:configure_paragraph(p,9,'555555',False,'right',0,3)

doc.core_properties.title='پیشنهاد هم‌مسیری و ساخت اعتبار پایدار — بانک پاسارگاد'
doc.save(OUTPUT)
print('planned pages', 5 + sum(1+len(x) for x in groups), 'sections',[(s[0],len(g),start) for s,g,start in zip(sections,groups,starts)])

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
