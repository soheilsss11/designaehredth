#!/usr/bin/env python3
"""Non-final, lossless-content draft of the supplied report in research layout.

Input report is kept as the OOXML package so links, charts/images, source
paragraphs and table contents remain intact. Table formatting is provisional:
standard Word cells, NOT the approved rounded-card design. This script is not
an automatic rounded-table converter. It must not be labelled final.
"""
from copy import deepcopy
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH

ROOT=Path(__file__).resolve().parents[1]
REPORT=ROOT/'.cache/report/source.docx'
REF=ROOT/'templates/research-layout/reference.docx'
OUT=ROOT/'research-report-content-draft.docx'

def change_title(cover, title):
    boxes=cover.xpath('.//w:txbxContent')
    if len(boxes)!=2:raise ValueError('Unexpected cover textbox alternatives')
    for box in boxes:
        nodes=box.xpath('.//*[local-name()="t"]')
        nodes[0].text=title
        for n in nodes[1:]:n.text=''
    # The original reference embeds its first internal-page heading after the
    # cover page break. Remove it, retaining the page-break run and cover shape.
    for r in cover.xpath('./w:r[w:t]'):
        cover.remove(r)

def main():
    if not REPORT.exists(): raise SystemExit('Extract report from origin/main to .cache/report/source.docx first')
    d=Document(REPORT);ref=Document(REF);body=d.element.body
    paras=list(d.paragraphs);title=paras[1].text
    assert title=='گزارش هوشمندی بازار و راهبرد رشد'
    with ZipFile(REF) as z:
        rids={}
        for old,name in [('rId4','word/media/image1.jpeg'),('rId9','word/media/image2.jpg'),('rId10','word/media/image3.jpg')]:
            rids[old]=d.part.get_or_add_image(BytesIO(z.read(name)))[0]
    def remap(el):
        for e in el.iter():
            for attr in (qn('r:id'),qn('r:embed'),qn('r:link')):
                if e.get(attr) in rids:e.set(attr,rids[e.get(attr)])
        return el
    bg=remap(deepcopy(ref._element.xpath('./w:background')[0]))
    d._element.insert(0,bg)
    settings=d.settings.element
    if settings.find(qn('w:displayBackgroundShape')) is None: settings.append(OxmlElement('w:displayBackgroundShape'))
    for section in d.sections:
        section.left_margin=Pt(72);section.right_margin=Pt(72)
        section.top_margin=Pt(72);section.bottom_margin=Pt(72)
        section.header_distance=Pt(30);section.footer_distance=Pt(33)
        section.different_first_page_header_footer=True
        for paragraph in section.header.paragraphs:
            ppr=paragraph._p.pPr
            if ppr is not None:
                border=ppr.find(qn('w:pBdr'))
                if border is not None:ppr.remove(border)
    # Move (not duplicate) the source title into the editable cover text box.
    body.remove(paras[1]._p)
    cover=[]
    for i in range(4):cover.append(remap(deepcopy(ref.paragraphs[i]._p)))
    change_title(cover[3],title)
    for index,p in enumerate(cover):body.insert(index,p)
    last=remap(deepcopy(ref.paragraphs[-1]._p));pr=last.get_or_add_pPr();pr.insert(0,OxmlElement('w:pageBreakBefore'));body.insert(len(body)-1,last)
    # Size figures to the reference's text area; embedded image bytes unchanged.
    available=d.sections[0].page_width-d.sections[0].left_margin-d.sections[0].right_margin
    for s in d.inline_shapes:
        if s.width>available:
            ratio=available/s.width;s.height=int(s.height*ratio);s.width=int(available)
    # Native source tables and all cell text remain untouched; their rectangular
    # fills are only an interim representation, not the approved round shapes.
    ratio=available/(d.sections[0].page_width-Pt(99.2))
    for t in d.tables:
        tbl=t._tbl
        for col in tbl.xpath('./w:tblGrid/w:gridCol'):
            value=col.get(qn('w:w'))
            if value and value.isdigit():col.set(qn('w:w'),str(round(int(value)*ratio)))
        multi=len(t.rows)>1
        for i,row in enumerate(t.rows):
            for cell in row.cells:
                cell.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
                pr=cell._tc.get_or_add_tcPr();width=pr.find(qn('w:tcW'))
                if width is not None and width.get(qn('w:type'))=='dxa':
                    val=width.get(qn('w:w'))
                    if val and val.isdigit():width.set(qn('w:w'),str(round(int(val)*ratio)))
                shd=pr.find(qn('w:shd'))
                if shd is None:shd=OxmlElement('w:shd');pr.append(shd)
                shd.set(qn('w:fill'),'EE3D50' if i==0 and multi else 'D2D1D1')
                for p in cell.paragraphs:
                    p.alignment=WD_ALIGN_PARAGRAPH.CENTER
                    for run in p.runs:
                        run.font.color.rgb=RGBColor.from_string('FFFFFF' if i==0 and multi else '303A40')
        p=tbl.tblPr
        borders=p.find(qn('w:tblBorders'))
        if borders is None:borders=OxmlElement('w:tblBorders');p.append(borders)
        for side in ('top','bottom','left','right','insideH','insideV'):
            edge=borders.find(qn('w:'+side))
            if edge is None:edge=OxmlElement('w:'+side);borders.append(edge)
            edge.set(qn('w:val'),'single');edge.set(qn('w:sz'),'8');edge.set(qn('w:color'),'FFFFFF')
    # Request the source-template fonts for Persian body/heading text. The
    # commercial fonts are not embedded and may fall back if not installed.
    # Iterate only original report paragraphs (not the reference cover shapes).
    for p in paras:
        if p is paras[1]:
            continue
        is_heading=p.style.name.startswith('Heading')
        for r in p._p.xpath('.//w:r'):
            props=r.get_or_add_rPr()
            fonts=props.find(qn('w:rFonts'))
            if fonts is None:
                fonts=OxmlElement('w:rFonts');props.insert(0,fonts)
            fonts.set(qn('w:cs'),'Doran' if is_heading else 'B Zar')
            if is_heading:
                color=props.find(qn('w:color'))
                if color is None:color=OxmlElement('w:color');props.append(color)
                color.set(qn('w:val'),'EE3D50')
    # The approved example uses Yekan Bakh for the editable table text.
    for t in d.tables:
        for r in t._tbl.xpath('.//w:r'):
            props=r.get_or_add_rPr();fonts=props.find(qn('w:rFonts'))
            if fonts is None:fonts=OxmlElement('w:rFonts');props.insert(0,fonts)
            fonts.set(qn('w:cs'),'Yekan Bakh')
    d.save(OUT);print(OUT)

if __name__=='__main__':main()
