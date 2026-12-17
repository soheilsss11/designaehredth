"""Append situation-section opener and introduction to the first nine pages."""
import sys
from pathlib import Path
from copy import deepcopy
import re
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement,parse_xml
from docx.oxml.ns import qn
from docx.shared import Pt,RGBColor
from docx.text.paragraph import Paragraph

root=Path(__file__).resolve().parents[1]
src=doc=body=None

def setup(source,base):
    global src,doc,body
    src=Document(source);doc=Document(base);body=doc.element.body
NS='xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"'
RED='EF4050'
def css(x,y,w,h,z=1):return f'position:absolute;margin-left:{x}pt;margin-top:{y}pt;width:{w}pt;height:{h}pt;z-index:{z};mso-position-horizontal-relative:page;mso-position-vertical-relative:page'
def shape(tag,x,y,w,h,fill=RED,z=1,stroke=None,extra=''):
    return f'<w:pict {NS}><v:{tag} style="{css(x,y,w,h,z)}" fillcolor="#{fill}" filled="{"f" if stroke else "t"}" stroked="{"t" if stroke else "f"}" strokecolor="#{stroke or fill}" strokeweight="0.65pt" {extra}/></w:pict>'
def line(x1,y1,x2,y2):
    if y1>y2 or (y1==y2 and x1>x2):x1,y1,x2,y2=x2,y2,x1,y1
    return f'<w:pict {NS}><v:line style="position:absolute;z-index:3;mso-position-horizontal-relative:page;mso-position-vertical-relative:page" from="{x1}pt,{y1}pt" to="{x2}pt,{y2}pt" strokecolor="#{RED}" strokeweight="0.65pt"/></w:pict>'
def paint(r,*items):
    for x in items:r._r.append(parse_xml(x))
def anchor():
    p=doc.add_paragraph();p.paragraph_format.page_break_before=True;p.paragraph_format.space_after=Pt(0);p.paragraph_format.line_spacing=Pt(1);r=p.add_run();r.font.size=Pt(1);return r
def txt(r,value,x,y,w,h,size,color='333333',bold=False,align='both',z=20):
    raw=f'<w:pict {NS}><v:shape type="#_x0000_t202" style="{css(x,y,w,h,z)};v-text-anchor:middle" filled="f" stroked="f"><v:textbox inset="0,0,0,0" style="mso-fit-shape-to-text:f;direction:rtl;mso-direction-alt:rtl"><w:txbxContent><w:p/></w:txbxContent></v:textbox></v:shape></w:pict>'
    pict=parse_xml(raw);box=pict.xpath('.//*[local-name()="txbxContent"]')[0];box.remove(box[0])
    if isinstance(value,int):node=deepcopy(src.paragraphs[value]._p)
    else:
        node=OxmlElement('w:p');run=OxmlElement('w:r');t=OxmlElement('w:t');t.text=value
        if value.startswith(' ') or value.endswith(' '):t.set('{http://www.w3.org/XML/1998/namespace}space','preserve')
        run.append(t);node.append(run)
    box.append(node);p=Paragraph(node,doc);p.alignment={'both':WD_ALIGN_PARAGRAPH.JUSTIFY,'center':WD_ALIGN_PARAGRAPH.CENTER,'right':WD_ALIGN_PARAGRAPH.LEFT}[align]
    pp=p._p.get_or_add_pPr()
    if pp.find(qn('w:bidi')) is None:pp.append(OxmlElement('w:bidi'))
    f=p.paragraph_format;f.left_indent=f.right_indent=f.first_line_indent=Pt(0);f.space_before=f.space_after=Pt(0);f.line_spacing=1.3;f.keep_with_next=False;f.page_break_before=False
    for run in p.runs:
        rp=run._r.get_or_add_rPr();fonts=rp.find(qn('w:rFonts'))
        if fonts is None:fonts=OxmlElement('w:rFonts');rp.insert(0,fonts)
        for a in ('ascii','hAnsi','eastAsia','cs'):fonts.set(qn('w:'+a),'Yekan Bakh')
        run.font.size=Pt(size);run.bold=bold;run.font.color.rgb=RGBColor.from_string(color)
        for tag,val in [('szCs',str(round(size*2))),('bCs','1' if bold else '0')]:
            e=rp.find(qn('w:'+tag))
            if e is None:e=OxmlElement('w:'+tag);rp.append(e)
            e.set(qn('w:val'),val)
        if rp.find(qn('w:rtl')) is None:rp.append(OxmlElement('w:rtl'))
    r._r.append(pict)
def badge(r,value,x,color=RED,fg='FFFFFF'):
    paint(r,shape('oval',x,546.52,27,27,color,10))
    txt(r,value,x,549,27,20,9.5,fg,False,'center',11)

def build(output, situation_index=12):
    # Page 10: short chapter label as in the reference; original full heading is
    # reproduced, editable, as page 11's title.
    chapter=re.sub(r'^\s*[۰-۹0-9]+\.\s*','',src.paragraphs[situation_index].text).split(':',1)[0].strip()
    if not chapter or len(chapter)>24:raise ValueError('Chapter label too long for its reference position; manual layout required')
    r=anchor();paint(r,shape('rect',0,0,595.28,595.28,'EF3D50',-20),shape('oval',394.8,278.1,36.8,36.8,'FFFFFF',4))
    txt(r,chapter,115,262,270,65,24,'FFFFFF',True,'right',5)
    # Page 11: outline and doors are independent editable objects, not a page image.
    r=anchor();badge(r,'۶',31.03)
    paint(r,shape('oval',503,98,17.7,17.7,RED,5),shape('roundrect',132.8,165.9,325.9,152.6,'FFFFFF',2,stroke=RED,extra='arcsize="25%"'),
          shape('oval',124,309,17.7,17.7,RED,5))
    txt(r,situation_index,160,87,335,34,10,RED,True,'right')
    for points in [(194,177,254,210),(254,210,254,311),(254,311,194,279),(194,279,194,177),
                   (328,177,270,210),(270,210,270,311),(270,311,328,279),(328,279,328,177)]:paint(r,line(*points))
    paint(r,shape('oval',242,239,5,5,'FFFFFF',4,stroke=RED),shape('oval',276,239,5,5,'FFFFFF',4,stroke=RED))
    txt(r,situation_index+1,74,342,446,100,8.5,'333333',False,'both')
    txt(r,situation_index+2,74,445,446,65,8.5,'333333',False,'both')
    doc.core_properties.title='صفحات ۱ تا ۱۱ پیشنهاد بانک پاسارگاد';doc.save(output)

if __name__ == '__main__':
    setup(sys.argv[1],sys.argv[2]);build(sys.argv[3])
