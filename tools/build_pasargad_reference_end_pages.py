"""Recreate only the three ending pages of the supplied dotone PDF.

The agency lockup and repeating background texture are individually extracted
assets; text, rules, circles and the bank logo remain separate Word objects.
Usage: python tools/build_pasargad_reference_end_pages.py OUTPUT.docx
"""
from pathlib import Path
from io import BytesIO
import sys
from PIL import Image
from docx import Document
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
import build_pasargad_pages_10_11 as L

ROOT=Path(__file__).resolve().parents[1]
def page():
    r=L.anchor()
    return r

def img(r,asset,x,y,w,h,z=4,back='606161'):
    with Path(asset).open('rb') as f:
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

def img_logo(r, path, x, y, width, height):
    # Fit the visible pixels, not the transparent canvas; never stretch a logo.
    with Image.open(path) as original:
        im=original.convert('RGBA')
        bbox=im.getchannel('A').getbbox()
        if not bbox:
            raise ValueError('The organization logo is transparent/empty')
        im=im.crop(bbox)
        ratio=min(width/im.width,height/im.height)
        w=im.width*ratio; h=im.height*ratio
        data=BytesIO(); im.save(data,format='PNG');data.seek(0)
    rid,_=L.doc.part.get_or_add_image(data)
    style=L.css(x+(width-w)/2,y+(height-h)/2,w,h,5)
    r._r.append(parse_xml(f'''<w:pict {L.NS} xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><v:rect style="{style}" fillcolor="#606161" stroked="f"><v:imagedata r:id="{rid}"/></v:rect></w:pict>'''))


def append_pages(doc, logo_path, standalone=False):
    """Append the reference ending; caller supplies the organization's PNG."""
    L.doc=doc; L.body=doc.element.body
    # Reference p36: agency lockup, divider and substituted bank mark.
    r=page();L.paint(r,L.shape('rect',0,0,595.28,595.28,'606161',-20))
    img(r,ROOT/'assets'/'aroun-reference-lockup.png',184,255,97,79)
    L.paint(r,L.shape('rect',298.2,249.1,1.5,92,'FFFFFF',4))
    img_logo(r,logo_path,332,251,78,89)
    text(r,'تهیه‌شده با احترام',173,499,250,19,9)
    text(r,'آژانس روابط عمومی آرون',173,522,250,19,10)

    # Reference p37: a separately selectable repeating texture, the mark and dots.
    r=page();L.paint(r,L.shape('rect',0,0,595.28,595.28,'606161',-20))
    img(r,ROOT/'assets'/'aroun-reference-pattern.png',0,0,595.28,595.28,-10)
    img(r,ROOT/'assets'/'aroun-reference-open-mark.png',270,275,66,63,5)
    for x,size in [(194,13.5),(223,20),(363,20),(399,13.5)]:
        L.paint(r,L.shape('oval',x,306.5-size/2,size,size,'9D9B9B',5))
    text(r,'ارتباطات و هماهنگی: arounidea.com',130,523,335,20,10)

    # Reference p38: all typography and details are independently editable.
    r=page();L.paint(r,L.shape('rect',0,0,595.28,595.28,'EF4050',-20))
    text(r,'ما انتخاب نهایی شما هستیم',150,266,295,28,16,'FFFFFF',True)
    english(r,'we are your final choice',150,298,295,25,16,False)
    # The reference's Latin slogan has visibly expanded letter spacing.
    props=r._r[-1].xpath('.//*[local-name()="rPr"]')[0]
    spacing=OxmlElement('w:spacing');spacing.set(qn('w:val'),'16');props.append(spacing)
    text(r,'خیابان انقلاب اسلامی، خیابان دانشگاه، خیابان ژاندارمری، پلاک ۴۸، واحد ۴ جنوبی',171,519,235,15,5.5)
    text(r,'کدپستی: ۱۳۱۵۶۸۳۶۵۷',316,537,77,14,6)
    english(r,'info@arounidea.com',200,537,80,14,6)
    L.paint(r,L.shape('rect',280,541,40,.6,'FFFFFF',5))
    img(r,ROOT/'assets'/'reference-location-icon.png',385,516,9,12,5,'EF4050')
    img(r,ROOT/'assets'/'reference-mail-icon.png',200,535,12,9,5,'EF4050')
    if standalone:
        first=doc.paragraphs[0]._p.get_or_add_pPr()
        first.remove(first.find(qn('w:pageBreakBefore')))


def replace_closing(doc, logo_path):
    """Retain the real source table on the preceding page, then add the ending."""
    body=doc.element.body
    children=list(body)
    if len(children)<4 or children[-2].tag != qn('w:tbl') or children[-3].tag != qn('w:p') or children[-4].tag != qn('w:p'):
        raise ValueError('Expected a closing anchor and source table at end of document')
    table=children[-2]; previous=children[-4]
    text=''.join(table.xpath('.//w:t/text()'))
    if len(text)>220:
        raise ValueError('Closing table is too long for the available space; manual pagination required')
    body.remove(children[-3])
    # The source table remains a genuine editable table, below page 30's text.
    boxes=previous.xpath('.//*[local-name()="txbxContent"]')
    last_text=''.join(boxes[-1].xpath('.//*[local-name()="t"]/text()')) if boxes else ''
    if len(last_text)>120 or len(text)>140:
        # Reserve a content-bearing page when the preceding body or source
        # table could otherwise collide; never hide or clip the source table.
        p=OxmlElement('w:p'); ppr=OxmlElement('w:pPr');p.append(ppr)
        ppr.append(OxmlElement('w:pageBreakBefore'))
        body.insert(list(body).index(table),p)
        after='3600'
    else:
        ppr=previous.get_or_add_pPr();after='9500'
    spacing=ppr.find(qn('w:spacing'))
    if spacing is None:
        spacing=OxmlElement('w:spacing');ppr.append(spacing)
    spacing.set(qn('w:after'),after)
    for shd in table.xpath('.//w:shd'):
        shd.set(qn('w:fill'),'FFFFFF')
    for run in table.xpath('.//w:r'):
        rp=run.find(qn('w:rPr'))
        if rp is None: rp=OxmlElement('w:rPr');run.insert(0,rp)
        for tag,val in [('color','5C5D5E'),('sz','15'),('szCs','15')]:
            el=rp.find(qn('w:'+tag))
            if el is None:el=OxmlElement('w:'+tag);rp.append(el)
            el.set(qn('w:val'),val)
    append_pages(doc,logo_path)


def main():
    doc=Document()
    sec=doc.sections[0]
    sec.page_width=sec.page_height=Pt(595.28)
    sec.top_margin=sec.bottom_margin=sec.left_margin=sec.right_margin=Pt(0)
    append_pages(doc,ROOT/'assets'/'pasargad-mark-cropped.png',standalone=True)
    doc.core_properties.title='سه صفحه پایانی پروپوزال پاسارگاد — بازسازی مرجع'
    doc.save(sys.argv[1])


if __name__=='__main__':main()
