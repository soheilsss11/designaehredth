"""Add Pasargad content to editable designs derived from dotone pages 7–9.

Usage: python tools/build_pasargad_pages_7_9.py source.docx output.docx
"""
import re
import sys
from copy import deepcopy
from pathlib import Path
from lxml import etree
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.shared import Pt, RGBColor
from docx.text.paragraph import Paragraph

root=Path(__file__).resolve().parents[1]
source=Document(sys.argv[1]);doc=Document(sys.argv[3] if len(sys.argv)>3 else root/'pasargad-pages-1-6.docx')
body=doc.element.body
# Reserve vertical space for the real footnote rather than clipping it at the page edge.
doc.sections[0].bottom_margin=Pt(55)
if '--questions' in sys.argv or '--themes-extra' in sys.argv or '--extended-questions' in sys.argv:
    # Footnotes need real page margins; paragraph indentation below is adjusted
    # so the approved page-seven body keeps its original physical position.
    doc.sections[0].left_margin=Pt(60);doc.sections[0].right_margin=Pt(60)
# Retain the authentic Word footnote part and its existing reference id.
rel=next((r for r in source.part.rels.values() if r.reltype==RT.FOOTNOTES),None)
if rel is not None:
    doc.part.relate_to(rel.target_part,RT.FOOTNOTES)
    # Keep footnote text and identity; use a smaller legible size so it fits.
    notes=etree.fromstring(rel.target_part.blob)
    ns={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
    for r in notes.xpath('.//w:footnote[not(@w:type)]//w:r[.//w:t]',namespaces=ns):
        rp=r.find(qn('w:rPr'))
        if rp is None:rp=OxmlElement('w:rPr');r.insert(0,rp)
        for tag in ('sz','szCs'):
            el=rp.find(qn('w:'+tag))
            if el is None:el=OxmlElement('w:'+tag);rp.append(el)
            el.set(qn('w:val'),'15')
        fonts=rp.find(qn('w:rFonts'))
        if fonts is None:fonts=OxmlElement('w:rFonts');rp.insert(0,fonts)
        for attr in ('ascii','hAnsi','eastAsia','cs'):fonts.set(qn('w:'+attr),'IRANYekan')
    for p in notes.xpath('.//w:footnote[not(@w:type)]/w:p',namespaces=ns):
        pp=p.find(qn('w:pPr'))
        if pp is None:pp=OxmlElement('w:pPr');p.insert(0,pp)
        ind=pp.find(qn('w:ind'))
        if ind is None:ind=OxmlElement('w:ind');pp.append(ind)
        ind.set(qn('w:left'),'1200');ind.set(qn('w:right'),'1200')
        jc=pp.find(qn('w:jc'))
        if jc is not None:jc.set(qn('w:val'),'both')
    rel.target_part._blob=etree.tostring(notes,encoding='UTF-8',xml_declaration=True,standalone=True)
NS='xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"'
RED='EF4050'

def css(x,y,w,h,z):
    return f'position:absolute;margin-left:{x}pt;margin-top:{y}pt;width:{w}pt;height:{h}pt;z-index:{z};mso-position-horizontal-relative:page;mso-position-vertical-relative:page'

def shape(tag,x,y,w,h,fill,z=1,outline=None,extra=''):
    return f'<w:pict {NS}><v:{tag} style="{css(x,y,w,h,z)}" filled="{"f" if outline else "t"}" fillcolor="#{fill}" stroked="{"t" if outline else "f"}" strokecolor="#{outline or fill}" strokeweight="0.65pt" {extra}/></w:pict>'

def paint(run,*parts):
    for s in parts:run._r.append(parse_xml(s))

def anchor():
    p=doc.add_paragraph();p.paragraph_format.page_break_before=True
    p.paragraph_format.space_before=Pt(0);p.paragraph_format.space_after=Pt(0);p.paragraph_format.line_spacing=Pt(1)
    run=p.add_run();run.font.size=Pt(1);return run

def format_p(p,size,color='333333',align='both',bold=False):
    pp=p._p.get_or_add_pPr()
    for numbering in pp.findall(qn('w:numPr')): pp.remove(numbering)
    if pp.find(qn('w:bidi')) is None:pp.append(OxmlElement('w:bidi'))
    p.alignment={'both':WD_ALIGN_PARAGRAPH.JUSTIFY,'right':WD_ALIGN_PARAGRAPH.LEFT,'center':WD_ALIGN_PARAGRAPH.CENTER}[align]
    fmt=p.paragraph_format;fmt.left_indent=fmt.right_indent=fmt.first_line_indent=Pt(0)
    fmt.space_before=Pt(0);fmt.space_after=Pt(0);fmt.line_spacing=1.3
    fmt.keep_with_next=False;fmt.keep_together=False;fmt.page_break_before=False
    for r in p.runs:
        rp=r._r.get_or_add_rPr();fonts=rp.find(qn('w:rFonts'))
        if fonts is None:fonts=OxmlElement('w:rFonts');rp.insert(0,fonts)
        for a in ('ascii','hAnsi','eastAsia','cs'):fonts.set(qn('w:'+a),'IRANYekan')
        r.font.size=Pt(size);r.font.color.rgb=RGBColor.from_string(color);r.bold=bold
        for tag,value in [('szCs',str(round(size*2))),('bCs','1' if bold else '0')]:
            e=rp.find(qn('w:'+tag))
            if e is None:e=OxmlElement('w:'+tag);rp.append(e)
            e.set(qn('w:val'),value)
        if rp.find(qn('w:rtl')) is None:rp.append(OxmlElement('w:rtl'))

def textbox(run,content,x,y,w,h,size,color='333333',align='both',bold=False,z=30):
    raw=f'''<w:pict {NS}><v:shape type="#_x0000_t202" style="{css(x,y,w,h,z)};v-text-anchor:middle" filled="f" stroked="f"><v:textbox inset="0,0,0,0" style="mso-fit-shape-to-text:f;direction:rtl;mso-direction-alt:rtl"><w:txbxContent><w:p/></w:txbxContent></v:textbox></v:shape></w:pict>'''
    pict=parse_xml(raw);tx=pict.xpath('.//*[local-name()="txbxContent"]')[0]
    tx.remove(tx[0])
    if isinstance(content,int):
        node=deepcopy(source.paragraphs[content]._p)
        if content in (8,9,10):
            pp=node.find(qn('w:pPr'))
            if pp is not None:
                for st in pp.findall(qn('w:pStyle')):pp.remove(st)
    else:
        node=OxmlElement('w:p');r=OxmlElement('w:r');t=OxmlElement('w:t');t.text=content;r.append(t);node.append(r)
    tx.append(node);p=Paragraph(node,doc);format_p(p,size,color,align,bold)
    run._r.append(pict)

def number(run,n,right=False):
    x=538.85 if right else 31.03
    paint(run,shape('oval',x,546.52,27,27,RED,10))
    textbox(run,str(n).translate(str.maketrans('0123456789','۰۱۲۳۴۵۶۷۸۹')),x,549,27,20,9,'FFFFFF','center',False,11)

def header(run,title):
    paint(run,shape('oval',503.4,88.2,17.7,17.7,RED,5))
    # Long headings are allowed two lines without squeezing the source text.
    textbox(run,title,195,84,301,55 if len(title)>75 else (42 if len(title)>45 else 26),9 if len(title)>75 else (10 if len(title)>45 else 11),RED,'right',True)

def attach_text(index,top,after=0):
    e=deepcopy(source.paragraphs[index]._p);body.insert(len(body)-1,e);p=Paragraph(e,doc)
    format_p(p,8.5);extended=any(flag in sys.argv for flag in ('--questions','--themes-extra','--extended-questions'))
    p.paragraph_format.left_indent=Pt(24.5 if extended else 84.5);p.paragraph_format.right_indent=Pt(34.3 if extended else 94.3)
    p.paragraph_format.space_before=Pt(top);p.paragraph_format.space_after=Pt(after)
    return p

# Page 7. All source paragraph text and the real note reference remain inline,
# so Word itself controls footnote placement. Shapes are independent objects.
r=anchor();number(r,2);header(r,source.paragraphs[3].text)
paint(r,shape('roundrect',142.3,98.4,36,36,'FFFFFF',2,outline=RED,extra='arcsize="50%"'),
      shape('rect',160,97.5,20,40,'FFFFFF',3),shape('rect',141,116,40,20,'FFFFFF',3),
      # Stop the decorative rule above the body, and before the heading's
      # left edge. Longer source headings must not be crossed by the rule.
      shape('rect',142.3,116,0.65,105,RED,4),shape('rect',160,98.4,30 if len(source.paragraphs[3].text)>45 else 90,.65,RED,4),
      shape('roundrect',420,447,36,36,'FFFFFF',2,outline=RED,extra='arcsize="50%"'),
      shape('rect',419,446,38,20,'FFFFFF',3),shape('rect',419,446,20,38,'FFFFFF',3),
      shape('rect',0,482.5,438,.65,RED,4),
      shape('rect',455.4,450 if len(source.paragraphs[4].text)+len(source.paragraphs[5].text)>800 else (390 if len(source.paragraphs[4].text)+len(source.paragraphs[5].text)>550 else 366),.65,
            15 if len(source.paragraphs[4].text)+len(source.paragraphs[5].text)>800 else (75 if len(source.paragraphs[4].text)+len(source.paragraphs[5].text)>550 else 99),RED,4))
# The exact source heading is in the top line above (not duplicated in body).
attach_text(4,245,8);attach_text(5,0,0)

# Page 8. Two intact, editable paragraphs. The red introduction panel adapts
# to the longer Pasargad copy rather than importing dотone text.
r=anchor();number(r,3,True);header(r,'هدف این سند')
extra_opening='--extended-questions' in sys.argv
paint(r,shape('roundrect',64.4,130.7,389.4,125 if extra_opening else 105,RED,2,extra='arcsize="50%"'),
      shape('roundrect',507.4,447,36,36,'FFFFFF',2,outline=RED,extra='arcsize="50%"'),
      shape('rect',506.5,446,38,20,'FFFFFF',3),shape('rect',525,446,20,38,'FFFFFF',3),
      shape('rect',507.4,119,0.65,346,RED,4),shape('rect',525,482.5,70,.65,RED,4),
      shape('rect',335.7,288 if extra_opening else 268,.65,125 if extra_opening else 105,RED,2))
textbox(r,6,85,141,348,105 if extra_opening else 83,8.5,'FFFFFF','both',False)
textbox(r,7,63,280 if extra_opening else 260,255,140 if extra_opening else 125,8.5,'333333','both',False)

if extra_opening:
    # Additional real introductory paragraphs, never an empty decorative page.
    if len(source.paragraphs[8].text)>500 or len(source.paragraphs[9].text)>400:
        raise ValueError('Extended opening requires manual pagination')
    r=anchor();number(r,4);header(r,'ادامه مرور کلان')
    for idx,y,height in ((8,134,170),(9,335,140)):
        paint(r,shape('roundrect',64,y,450,height,'FFFFFF',2,outline=RED,extra='arcsize="25%"'))
        textbox(r,idx,84,y+14,410,height-28,8.5,'333333','both',False)


# When source items are full questions rather than labelled themes, keep each
# question intact and avoid inventing pill labels from the whole paragraph.
if '--themes-extra' in sys.argv:
    r=anchor();number(r,4);header(r,'راه‌حل آرون')
    textbox(r,8,100,122,395,98,8.5,'333333','both',False)
    for i,idx in enumerate((9,10,11)):
        y=248.6+i*65
        paint(r,shape('roundrect',79.4,y,424,51,'FFFFFF',3,outline=RED,extra='arcsize="50%"'),
              shape('roundrect',365,y-12,124,25,RED,5,extra='arcsize="50%"'))
        textbox(r,re.split(r'[:：]',source.paragraphs[idx].text,maxsplit=1)[0],370,y-10,114,20,7.5,'FFFFFF','center',True,6)
        textbox(r,idx,100,y+18,381,27,8,'333333','center',False)
    paint(r,shape('roundrect',79.4,458,424,45,RED,3,extra='arcsize="50%"'))
    textbox(r,12,100,465,381,32,8.5,'FFFFFF','center',False)
elif '--questions' in sys.argv or extra_opening:
    r=anchor();number(r,5 if extra_opening else 4);header(r,source.paragraphs[3].text)
    for i,idx in enumerate((10,11,12) if extra_opening else (8,9,10)):
        y=144+i*99
        paint(r,shape('roundrect',79.4,y,424,86,'FFFFFF',3,outline=RED,extra='arcsize="30%"'))
        textbox(r,idx,100,y+12,381,64,8.5,'333333','both',False)
    paint(r,shape('roundrect',79.4,458,424,45,RED,3,extra='arcsize="50%"'))
    textbox(r,13 if extra_opening else 11,100,465,381,32,8.5,'FFFFFF','center',False)
else:
    # Page 9. Three rows correspond to the three source themes. Full source
    # paragraphs are kept intact rather than manufacturing a fourth theme.
    r=anchor();number(r,4);header(r,'راه‌حل آرون')
    for i,idx in enumerate((8,9,10)):
        y=248.6+i*65
        paint(r,shape('roundrect',79.4,y,424,51,'FFFFFF',3,outline=RED,extra='arcsize="50%"'),
              shape('roundrect',365,y-12,124,25,RED,5,extra='arcsize="50%"'))
        textbox(r,re.split(r'[:：]',source.paragraphs[idx].text,maxsplit=1)[0],370,y-10,114,20,7.5,'FFFFFF','center',True,6)
        textbox(r,idx,100,y+18,381,27,8,'333333','center',False)
    paint(r,shape('roundrect',79.4,458,424,45,RED,3,extra='arcsize="50%"'))
    textbox(r,11,100,465,381,32,8.5,'FFFFFF','center',False)

doc.core_properties.title='صفحات ۱ تا ۹ پیشنهاد بانک پاسارگاد'
doc.save(sys.argv[2])
