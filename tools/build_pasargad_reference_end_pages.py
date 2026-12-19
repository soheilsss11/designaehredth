"""Recreate only the three ending pages of the supplied dotone PDF.

The agency lockup and repeating background texture are individually extracted
assets; text, rules, circles and the bank logo remain separate Word objects.
Usage: python tools/build_pasargad_reference_end_pages.py OUTPUT.docx
"""
from pathlib import Path
import sys
from docx import Document
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
import build_pasargad_pages_10_11 as L

ROOT=Path(__file__).resolve().parents[1]
L.doc=Document()
L.body=L.doc.element.body
L.doc.sections[0].page_width=Pt(595.28)
L.doc.sections[0].page_height=Pt(595.28)
L.doc.sections[0].top_margin=Pt(0)
L.doc.sections[0].bottom_margin=Pt(0)
L.doc.sections[0].left_margin=Pt(0)
L.doc.sections[0].right_margin=Pt(0)

def page():
    r=L.anchor()
    if len(L.doc.paragraphs)==1:
        r._r.getparent().get_or_add_pPr().remove(r._r.getparent().get_or_add_pPr().find(qn('w:pageBreakBefore')))
    return r

def img(r,asset,x,y,w,h,z=4,back='606161'):
    with (ROOT/'assets'/asset).open('rb') as f:
        rid,_=L.doc.part.get_or_add_image(f)
    r._r.append(parse_xml(f'''<w:pict {L.NS} xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><v:rect style="{L.css(x,y,w,h,z)}" fillcolor="#{back}" stroked="f"><v:imagedata r:id="{rid}"/></v:rect></w:pict>'''))

def text(r,value,x,y,w,h,size,color='FFFFFF',bold=False):
    L.txt(r,value,x,y,w,h,size,color,bold,'center',10)

def english(r,value,x,y,w,h,size,bold=False):
    text(r,value,x,y,w,h,size,'FFFFFF',bold)
    shape=r._r[-1]
    p=shape.xpath('.//*[local-name()="pPr"]')[0]
    bidi=p.find(qn('w:bidi'))
    if bidi is not None:p.remove(bidi)
    for rtl in shape.xpath('.//*[local-name()="rtl"]'):
        rtl.getparent().remove(rtl)

# Reference p36: agency lockup, divider and substituted bank mark.
r=page();L.paint(r,L.shape('rect',0,0,595.28,595.28,'606161',-20))
img(r,'aroun-reference-lockup.png',184,255,97,79)
L.paint(r,L.shape('rect',298.2,249.1,1.5,92,'FFFFFF',4))
img(r,'pasargad-mark-cropped.png',332,251,78,89,5)
text(r,'تهیه‌شده با احترام',173,499,250,19,9)
text(r,'آژانس روابط عمومی آرون',173,522,250,19,10)

# Reference p37: a separately selectable repeating texture, the mark and dots.
r=page();L.paint(r,L.shape('rect',0,0,595.28,595.28,'606161',-20))
img(r,'aroun-reference-pattern.png',0,0,595.28,595.28,-10)
img(r,'aroun-reference-open-mark.png',270,275,66,63,5)
for x,size in [(194,13.5),(223,20),(363,20),(399,13.5)]:
    L.paint(r,L.shape('oval',x,306.5-size/2,size,size,'9D9B9B',5))
text(r,'ارتباطات و هماهنگی: arounidea.com',130,523,335,20,10)

# Reference p38: all typography and details are independently editable.
r=page();L.paint(r,L.shape('rect',0,0,595.28,595.28,'EF4050',-20))
text(r,'ما انتخاب نهایی شما هستیم',150,266,295,28,16,'FFFFFF',True)
english(r,'we are your final choice',145,298,305,25,16,False)
# The reference's Latin slogan has visibly expanded letter spacing.
props=r._r[-1].xpath('.//*[local-name()="rPr"]')[0]
spacing=OxmlElement('w:spacing');spacing.set(qn('w:val'),'16');props.append(spacing)
text(r,'خیابان انقلاب اسلامی، خیابان دانشگاه، خیابان ژاندارمری، پلاک ۴۸، واحد ۴ جنوبی',150,519,235,15,5.5)
text(r,'کدپستی: ۱۳۱۵۶۸۳۶۵۷',316,537,77,14,6)
english(r,'info@arounidea.com',212,537,80,14,6)
L.paint(r,L.shape('rect',280,541,45,.6,'FFFFFF',5))
img(r,'reference-location-icon.png',385,516,9,12,5,'EF4050')
img(r,'reference-mail-icon.png',200,535,12,9,5,'EF4050')
L.doc.core_properties.title='سه صفحه پایانی پروپوزال پاسارگاد — بازسازی مرجع'
L.doc.save(sys.argv[1])
