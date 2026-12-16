"""Construct an editable Pasargad proposal based on the reference page plan.

Usage: python tools/build_pasargad_reference.py SOURCE.docx OUTPUT.docx
The source DOCX supplies paragraphs, tables, and footnotes; the approved cover
is copied from cover-pasargad-transparent-v2.docx. No original text is rewritten.
"""
import json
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

ROOT = Path(__file__).resolve().parents[1]
source, output = sys.argv[1:3]
plan = json.loads((ROOT/'plans/pasargad-dotone-pages.json').read_text())['pages']
original = Document(source)
paragraphs = [deepcopy(p._p) for p in original.paragraphs]
tables = [deepcopy(t._element) for t in original.tables]
doc = Document(source)
body = doc.element.body
for element in list(body):
    if element.tag != qn('w:sectPr'):
        body.remove(element)
sec = doc.sections[0]
sec.page_width = sec.page_height = Pt(595.276)
sec.top_margin = Pt(0); sec.bottom_margin = Pt(40)
sec.left_margin = sec.right_margin = Pt(88)
for footer in (sec.footer, sec.first_page_footer):
    for p in footer.paragraphs:
        p.clear()

WNS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
RED='EF4050'; FONT='IRANYekan'

def css(x,y,w,h,z):
    return f'position:absolute;margin-left:{x}pt;margin-top:{y}pt;width:{w}pt;height:{h}pt;z-index:{z};mso-position-horizontal-relative:page;mso-position-vertical-relative:page'

def shape(tag,x,y,w,h,color,z=2,stroke=None,extra=''):
    return f'<w:pict {WNS}><v:{tag} style="{css(x,y,w,h,z)}" fillcolor="#{color}" filled="{"f" if stroke else "t"}" stroked="{"t" if stroke else "f"}" strokecolor="#{stroke or color}" strokeweight="0.7pt" {extra}/></w:pict>'

def textshape(text,x,y,w,h,size,color='333333',z=20,align='center',bold=False):
    return f'''<w:pict {WNS}><v:shape type="#_x0000_t202" style="{css(x,y,w,h,z)};v-text-anchor:middle" filled="f" stroked="f"><v:textbox inset="0,0,0,0" style="mso-fit-shape-to-text:f;direction:rtl;mso-direction-alt:rtl"><w:txbxContent><w:p><w:pPr><w:bidi/><w:jc w:val="{align}"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="{FONT}" w:hAnsi="{FONT}" w:cs="{FONT}"/><w:sz w:val="{round(size*2)}"/><w:szCs w:val="{round(size*2)}"/><w:color w:val="{color}"/><w:rtl/><w:cs/>{'<w:b/><w:bCs/>' if bold else ''}</w:rPr><w:t xml:space="preserve">{escape(text)}</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict>'''

def image(path,x,y,w,h,z=5,fill=None):
    with (ROOT/path).open('rb') as f: rid,_=doc.part.get_or_add_image(f)
    return f'<w:pict {WNS}><v:rect style="{css(x,y,w,h,z)}" fillcolor="#{fill or RED}" stroked="f"><v:imagedata r:id="{rid}"/></v:rect></w:pict>'

def paint(run,parts):
    for item in parts: run._r.append(parse_xml(item))

def anchor():
    p=doc.add_paragraph(); p.paragraph_format.page_break_before=True
    p.paragraph_format.space_before=Pt(0); p.paragraph_format.space_after=Pt(0)
    p.paragraph_format.line_spacing=Pt(1)
    r=p.add_run();r.font.size=Pt(1)
    return r

def persian(n): return str(n).translate(str.maketrans('0123456789','۰۱۲۳۴۵۶۷۸۹'))
def number(run,page,redbg=False):
    n=page-5; x=539 if page%2==0 else 31
    c='FFFFFF' if redbg else RED; fg=RED if redbg else 'FFFFFF'
    paint(run,[shape('oval',x,546,27,27,c,30),textshape(persian(n),x,548,27,22,9,fg,31)])

def configure(p,size,color,bold,align='both',after=7):
    pp=p._p.get_or_add_pPr()
    if pp.find(qn('w:bidi')) is None: pp.append(OxmlElement('w:bidi'))
    p.alignment={'both':WD_ALIGN_PARAGRAPH.JUSTIFY,'right':WD_ALIGN_PARAGRAPH.LEFT,'center':WD_ALIGN_PARAGRAPH.CENTER}[align]
    f=p.paragraph_format; f.left_indent=f.right_indent=f.first_line_indent=Pt(0)
    f.space_before=Pt(0);f.space_after=Pt(after);f.line_spacing=1.45
    f.keep_with_next=False;f.keep_together=False;f.page_break_before=False
    for run in p.runs:
        rp=run._r.get_or_add_rPr(); fonts=rp.find(qn('w:rFonts'))
        if fonts is None: fonts=OxmlElement('w:rFonts');rp.insert(0,fonts)
        for key in ('ascii','hAnsi','eastAsia','cs'): fonts.set(qn('w:'+key),FONT)
        run.font.size=Pt(size);run.font.color.rgb=RGBColor.from_string(color);run.bold=bold
        for tag,value in [('szCs',str(round(size*2))),('bCs','1' if bold else '0')]:
            e=rp.find(qn('w:'+tag))
            if e is None:e=OxmlElement('w:'+tag);rp.append(e)
            e.set(qn('w:val'),value)
        for tag in ('rtl','cs'):
            if rp.find(qn('w:'+tag)) is None:rp.append(OxmlElement('w:'+tag))

def spacer(y):
    p=doc.add_paragraph();p.paragraph_format.space_before=Pt(y);p.paragraph_format.space_after=Pt(0);p.paragraph_format.line_spacing=Pt(1)
    p.add_run().font.size=Pt(1)

def para(index,size=9,color='333333',bold=False,align='both',after=7):
    element=deepcopy(paragraphs[index]);body.insert(len(body)-1,element)
    p=Paragraph(element,doc);configure(p,size,color,bold,align,after);return p

def table(index,color):
    e=deepcopy(tables[index]);body.insert(len(body)-1,e)
    t=Table(e,doc)
    for row in t.rows:
        for cell in row.cells:
            pr=cell._tc.get_or_add_tcPr()
            for tag in ('shd','tcBorders'):
                for child in pr.findall(qn('w:'+tag)): pr.remove(child)
            for p in cell.paragraphs:configure(p,8,color,False,'center',1)

# Import the exact approved cover, remapping its image relationship.
coverdoc=Document(ROOT/'cover-pasargad-transparent-v2.docx')
cover=deepcopy(coverdoc.paragraphs[0]._p)
for el in cover.xpath('.//*[local-name()="imagedata"]'):
    old=el.get(qn('r:id')); part=coverdoc.part.rels[old].target_part
    from io import BytesIO
    new,_=doc.part.get_or_add_image(BytesIO(part.blob));el.set(qn('r:id'),new)
body.insert(len(body)-1,cover)

# Generic templates use editable VML objects; all substantive source text is
# copied as native Word paragraphs (including its original footnote reference).
for entry in plan[1:]:
    page=entry['page']; ids=entry.get('paragraphs',[]);run=anchor()
    redbg=page in (3,4,5,6,10,26,30,32,34,38)
    graybg=page in (2,36,37)
    if redbg:paint(run,[shape('rect',0,0,595.276,595.276,RED,-20)])
    if graybg:paint(run,[shape('rect',0,0,595.276,595.276,'606161',-20)])
    if 6<=page<=35:number(run,page,redbg)
    if page==2:
        spacer(480);table(0,'FFFFFF');continue
    if page==3:
        paint(run,[image('assets/aroun-square-mark.png',219,219,157,157)]);continue
    if page==4:
        paint(run,[image('assets/aroun-round-mark.png',410,150,93,93),shape('rect',88,526,412,.7,'FFFFFF')])
        spacer(92)
        intro=['درباره آرون','آرون یک آژانس PR (روابط عمومی) تمام خدمت است که با بهره‌گیری از مجموعه‌ای از استراتژی‌ها و تاکتیک‌ها، هدف خود را بر پایه ایجاد اعتماد پایدار و ساختن تصویری معتبر و اثرگذار از برندهای شخصی و سازمانی بنا نهاده است.','ما با اتکا به پژوهش‌های عمیق و روایت‌پردازی هنرمندانه، به برندهایی که در مسیر شکل‌دهی، تثبیت یا تحول گام برمی‌دارند، کمک می‌کنیم تا حضور عمومی خود را آگاهانه، منسجم و معتبر بسازند.','رویکرد آرون، تلفیقی از تحلیل دقیق واقعیت، طراحی پیام منسجم و در نهایت اجرای خلاقانه است تا هر کنش ارتباطی، گامی در جهت ایجاد و تثبیت اعتبار و نفوذ پایدار در ذهن عموم باشد.']
        for i,s in enumerate(intro):
            p=doc.add_paragraph(s);configure(p,14 if i==0 else 8.5,'FFFFFF',i==0,'right' if i==0 else 'both',8)
        continue
    if page==5:
        paint(run,[shape('oval',440,165,37,37,'FFFFFF'),textshape('مسیر پیش رو',110,165,320,40,24,'FFFFFF',6,'left',True),shape('rect',110,228,355,.7,'FFFFFF')])
        for i,(title,num) in enumerate([('مروری کلان',1),('بررسی وضعیت فعلی',5),('راه‌حل چیست؟',21),('مدل پیشنهادی همکاری',29)]):
            y=252+46*i;paint(run,[shape('oval',451,y,15,15,'FFFFFF',6),textshape(persian(num),451,y,15,15,8,RED,7),textshape(title,100,y-3,330,22,12,'FFFFFF',7,'left',True)])
        continue
    if page in (6,10,26,30,32,34):
        label={6:'مروری کلان',10:original.paragraphs[12].text,26:original.paragraphs[25].text,30:original.paragraphs[37].text,32:original.paragraphs[45].text,34:original.paragraphs[47].text}[page]
        paint(run,[shape('oval',372,278,36,36,'FFFFFF',5)])
        # Original headings remain normal, editable paragraphs instead of raster graphics.
        spacer(260)
        if ids:para(ids[0],20,'FFFFFF',True,'center',0)
        else:
            p=doc.add_paragraph(label);configure(p,22,'FFFFFF',True,'center',0)
        continue
    if page in (20,21,22,23):
        paint(run,[shape('roundrect',110,160,380,230,'FFFFFF',5,stroke=RED,extra='arcsize="45%"'),shape('rect',0,276,110,.6,RED,6),shape('oval',103,268,16,16,RED,7)])
        continue
    if page==28:
        # Five editable layers, matching the five items in the source.
        colors=['EB97A2','EA6376','EF3D50','D72943','C42033']
        for i,c in enumerate(colors):
            w=92+i*62; x=(595.276-w)/2; y=151+i*65
            paint(run,[shape('roundrect',x,y,w,57,c,5+i,extra='arcsize="35%"'),textshape(persian(i+1),x+w+8,y+10,22,28,12,RED,20+i)])
        continue
    if page in (36,37,38):
        if page==36:
            paint(run,[image('assets/aroun-round-mark.png',180,250,90,90,5,'606161'),shape('rect',297,242,.8,110,'FFFFFF',6),image('assets/pasargad-mark-cropped.png',333,250,78.75,90,7,'606161')])
            spacer(456);table(1,'FFFFFF')
        elif page==37:
            paint(run,[image('assets/aroun-round-mark.png',260,255,75,75,5,'606161')])
        else:
            paint(run,[image('assets/aroun-round-mark.png',260,255,75,75)])
        continue
    # Content pages: fixed page-specific starting points and decorative frames.
    if page in (12,14,16,18):
        paint(run,[shape('roundrect',321,205,275,58,RED,5,extra='arcsize="60%"'),shape('rect',0,361,430,.7,RED,5),shape('oval',422,352,18,18,RED,6)])
        spacer(160);p=para(ids[0],12,'555555',True,'right',0);p.paragraph_format.right_indent=Pt(150);continue
    if page in (13,15,17,19,24,25,33,35):
        paint(run,[shape('roundrect',131,116,323,245,'FFFFFF',3,stroke=RED,extra='arcsize="35%"'),shape('rect',0,360,131,.7,RED,4),shape('oval',122,352,18,18,RED,5)])
    if page==27:
        paint(run,[shape('roundrect',100,193,395,200,'FFFFFF',3,stroke=RED,extra='arcsize="50%"'),shape('rect',0,293,100,.7,RED,4)])
    if page==31:
        for j in range(3):
            paint(run,[shape('roundrect',72,112+j*61,445,55,'FFFFFF',3,stroke=RED,extra='arcsize="40%"')])
    if page==29:
        for j in range(5):
            paint(run,[shape('roundrect',72,68+j*72,445,55,'FFFFFF',3,stroke=RED,extra='arcsize="50%"')])
    y={7:120,8:95,9:90,11:160,13:205,15:205,17:205,19:205,24:200,25:200,27:260,29:58,31:100,33:205,35:175}.get(page,150)
    spacer(y)
    for j,idx in enumerate(ids):
        heading=idx in (3,27,29,31,33,35,49)
        size=7 if page in (29,31) else (11 if heading else 9)
        after = 2 if page in (29,31) else 7
        if page == 29 and idx in (28,30,32,34,36): after = 42
        if page == 31 and idx in (40,42,44): after = 20
        p=para(idx,size,RED if heading else '333333',heading,'right' if heading else 'both',after)
        if page in (29,31):
            p.paragraph_format.right_indent=Pt(30)
            p.paragraph_format.line_spacing=1.15

doc.core_properties.title='پیشنهاد هم‌مسیری و ساخت اعتبار پایدار — بانک پاسارگاد'
doc.save(output)
print('Saved',output)
