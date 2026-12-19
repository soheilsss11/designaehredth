"""Complete pages 26–32 using source paragraphs 37–50 and final source table.

Usage: python tools/build_proposal_remaining_26_32.py SOURCE.docx BASE_25 OUT
The exact text and final 1x1 table come from SOURCE; three real examples are
shown, and text-free reference ending pages are intentionally omitted.
"""
import re,sys
from copy import deepcopy
from docx.oxml import OxmlElement, parse_xml
from pathlib import Path
from docx.oxml.ns import qn
from docx.shared import Pt,RGBColor
import build_pasargad_pages_10_11 as L
import build_proposal_pages_12_14 as P


def label_page(index,number):
    value=L.src.paragraphs[index].text
    if len(value)>42:raise ValueError(f'Heading {index} exceeds layout limit')
    r=L.anchor();L.badge(r,number,538.85)
    L.paint(r,L.shape('roundrect',361.8,205.3,249.5,57.7,'EF3D50',4,extra='arcsize="55%"'),
            L.shape('oval',378.9,225.3,17.7,17.7,'FFFFFF',5),
            L.shape('rect',0,361.4,431.2,.7,L.RED,3),L.shape('oval',422.3,351.5,17.7,17.7,L.RED,4))
    L.txt(r,index,115,274,321,67,22,L.RED,True,'right',5)


def global_examples():
    if len(L.src.paragraphs[38].text)>180:raise ValueError('Global introduction too long')
    r=L.anchor();L.badge(r,'۲۱',31.03)
    # A top curve and three separate editable outlined cards adapted to the
    # three examples in the source (rather than four in the reference).
    L.paint(r,L.shape('roundrect',216.65,55,239.5,55,'FFFFFF',2,stroke=L.RED,extra='arcsize="35%"'),
            L.shape('rect',215,102,242,26,'FFFFFF',3),
            L.shape('oval',207.8,98,17.7,17.7,L.RED,5))
    L.txt(r,38,74,125,415,38,8.5,'333333',False,'both')
    for i in range(3):
        case=39+i*2;lesson=case+1
        if len(L.src.paragraphs[case].text)>210 or len(L.src.paragraphs[lesson].text)>170:
            raise ValueError(f'Example {i+1} too long; manual pagination required')
        y=169+i*115
        L.paint(r,L.shape('roundrect',60,y,425,106,'FFFFFF',4,stroke=L.RED,extra='arcsize="24%"'))
        L.txt(r,case,75,y+9,395,50,8.5,'333333',False,'both',8)
        L.txt(r,lesson,75,y+59,395,43,8.5,'333333',False,'both',8)


def cooperation_divider():
    heading=L.src.paragraphs[47].text
    chapter=re.sub(r'^\s*[۰-۹0-9]+\.\s*','',heading).strip()
    if not chapter or len(chapter)>44:raise ValueError('Cooperation heading too long')
    r=L.anchor();L.paint(r,L.shape('rect',0,0,595.28,595.28,'EF3D50',-20),
                         L.shape('oval',419,278.15,36.78,36.78,'FFFFFF',4))
    L.badge(r,'۲۴',538.85)
    L.txt(r,chapter,120,255,290,105,28,'FFFFFF',True,'right',5)


def cooperation_content():
    if len(L.src.paragraphs[48].text)>350 or len(L.src.paragraphs[49].text)>35 or len(L.src.paragraphs[50].text)>300:
        raise ValueError('Cooperation section exceeds layout limit')
    r=L.anchor();L.badge(r,'۲۵',31.03)
    L.paint(r,L.shape('roundrect',76,147,443,107,'FFFFFF',2,stroke=L.RED,extra='arcsize="100%"'),
            L.shape('rect',206,254,.65,123,L.RED,2),L.shape('roundrect',206,354,86,46,'FFFFFF',2,stroke=L.RED,extra='arcsize="50%"'),
            L.shape('rect',205,353,88,24,'FFFFFF',3),L.shape('rect',229,353,65,49,'FFFFFF',3),
            L.shape('rect',206,254,.65,123,L.RED,4),L.shape('rect',229,399,115,.65,L.RED,4),L.shape('oval',452,391,17.7,17.7,L.RED,4))
    L.txt(r,47,115,75,360,35,12.5,L.RED,True,'right')
    L.txt(r,48,118,170,357,80,8.5,'333333',False,'both')
    L.txt(r,49,340,384,105,35,12.5,L.RED,True,'right')
    L.txt(r,50,118,440,357,70,8.5,'333333',False,'both')


def final_page():
    if len(L.src.tables)!=2 or len(L.src.tables[1].rows)!=1 or len(L.src.tables[1].columns)!=1:
        raise ValueError('Expected one-cell closing table; manual adaptation required')
    r=L.anchor();L.paint(r,L.shape('rect',0,0,595.28,595.28,'5C5D5E',-20))
    # Retain the source contact table and introduce the existing agency mark,
    # independently selectable, as on the reference's dark closing page.
    mark=Path(__file__).resolve().parents[1]/'assets/aroun-round-mark.png'
    with mark.open('rb') as f:
        rid,_=L.doc.part.get_or_add_image(f)
    r._r.append(parse_xml(f'''<w:pict {L.NS} xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><v:rect style="{L.css(270,241,55,55,5)}" fillcolor="#5C5D5E" stroked="f"><v:imagedata r:id="{rid}"/></v:rect></w:pict>'''))
    # Deep-copy the real editable table, not a screenshot or fabricated text.
    p=r._r.getparent();ppr=p.get_or_add_pPr();spacing=ppr.find(qn('w:spacing'))
    if spacing is None:spacing=OxmlElement('w:spacing');ppr.append(spacing)
    spacing.set(qn('w:after'),'9600')  # contact information near the lower edge
    table=deepcopy(L.src.tables[1]._tbl)
    tblpr=table.find(qn('w:tblPr'))
    jc=tblpr.find(qn('w:jc'))
    if jc is None:jc=OxmlElement('w:jc');tblpr.append(jc)
    jc.set(qn('w:val'),'center')
    for cell in table.xpath('.//w:tc'):
        tcpr=cell.find(qn('w:tcPr'))
        if tcpr is None:tcpr=OxmlElement('w:tcPr');cell.insert(0,tcpr)
        shade=tcpr.find(qn('w:shd'))
        if shade is None:shade=OxmlElement('w:shd');tcpr.append(shade)
        shade.set(qn('w:val'),'clear');shade.set(qn('w:fill'),'5C5D5E')
    for para in table.xpath('.//w:p'):

        pp=para.find(qn('w:pPr'))
        if pp is None:pp=OxmlElement('w:pPr');para.insert(0,pp)
        align=pp.find(qn('w:jc'))
        if align is None:align=OxmlElement('w:jc');pp.append(align)
        align.set(qn('w:val'),'center')
        bidi=pp.find(qn('w:bidi'))
        if bidi is None:pp.append(OxmlElement('w:bidi'))
        for run in para.xpath('./w:r'):
            rp=run.find(qn('w:rPr'))
            if rp is None:rp=OxmlElement('w:rPr');run.insert(0,rp)
            for tag,val in [('color','FFFFFF'),('sz','19'),('szCs','19')]:
                e=rp.find(qn('w:'+tag))
                if e is None:e=OxmlElement('w:'+tag);rp.append(e)
                e.set(qn('w:val'),val)
    L.body.insert(len(L.body)-1,table)


def build(output):
    label_page(37,'۲۰');global_examples();label_page(45,'۲۲');P.description_page(46,'۲۳')
    cooperation_divider();cooperation_content();final_page()
    L.doc.core_properties.title='پروپوزال بانک پاسارگاد'
    L.doc.save(output)

if __name__=='__main__':
    L.setup(sys.argv[1],sys.argv[2]);build(sys.argv[3])
