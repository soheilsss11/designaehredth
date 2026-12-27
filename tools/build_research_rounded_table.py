#!/usr/bin/env python3
"""Recreate the supplied four-column rounded-card table as editable Word shapes.

Keeps source text, order, colors and relative positions; preserves the separate
research template and does not put the reference screenshot into the document.
Requires python-docx. Run build_research_sample.py first.
"""
from pathlib import Path
from xml.sax.saxutils import escape
from docx import Document
from docx.oxml import parse_xml
from docx.shared import Pt

ROOT=Path(__file__).resolve().parents[1]
SOURCE=ROOT/'research-layout-sample-5-pages.docx'
OUT=ROOT/'research-layout-rounded-table-sample.docx'

# Coordinates are the colored rectangles measured on the 900×742 reference.
# Lines are explicit to reproduce the reference's line breaks, not screenshot text.
CELLS=[
    (93,88,176,44,'کارکرد ارتباطی','head'),
    (283,88,176,44,'تاکتیک ارتباطی','head'),
    (473,88,176,44,'عموم راهبردی','head'),
    (663,88,176,44,'راهبرد','head'),
    (93,149,176,81,'بهره‌گیری از دیدگاه‌های\nتخصصی و تقویت گفتمان\nعلمی','light'),
    (93,236,176,81,'مشارکت ذی‌نفعان در\nتصمیم‌سازی و سیاست\nگذاری ارتباطی','light'),
    (93,329,176,81,'توسعه تعامل، اعتماد و\nمشارکت اجتماعی','light'),
    (93,416,176,81,'تقویت ارتباط مستمر، اعتماد\nمتقابل و توسعه مشارکت','light'),
    (93,503,176,81,'توسعه همکاری، هماهنگی\nو هم‌افزایی میان‌سازمانی','light'),
    (93,590,176,81,'گسترش تعاملات علمی،\nفرهنگی و رسانه‌ای در سطح\nبین‌المللی','light'),
    (283,149,176,81,'میزگردهای تخصصی','light'),
    (283,236,176,81,'نشست‌های مشورتی\nذی‌نفعان','light'),
    (283,329,176,81,'نشست‌های جامعه\nمحور','light'),
    (283,416,176,81,'نشست‌های ذی‌نفعان','light'),
    (283,503,176,81,'نشست‌های همکاری\nنهادی','light'),
    (283,590,176,81,'همایش‌ها و کنفرانس‌های\nبین‌المللی','light'),
    (473,149,176,168,'نخبگان،\nدانشگاهیان و\nصاحب‌نظران','light'),
    (473,329,176,81,'مجاوران','light'),
    (473,416,176,81,'واقفان، خیرین و\nناذران','light'),
    (473,503,176,81,'نهادهای حاکمیتی و\nسازمان‌های همکار','light'),
    (473,590,176,81,'شیعیان و مخاطبان\nبین‌المللی','light'),
    (663,149,176,168,'برنامه‌ریزی\nمبتنی بر\nپژوهش و\nافکارسنجی','dark'),
    (663,329,176,342,'ارتباط با عموم‌های\nکلیدی','dark'),
]
NS='xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"'

def row_layout(cells):
    """Size each row from its longest text; keep spanning cells aligned.

    New input may require different explicit line breaks. No content is clipped:
    overfull layouts fail rather than silently spilling into the footer.
    """
    row_keys=[149,236,329,416,503,590]
    gap=4.0
    heights=[]
    for key in row_keys:
        count=max(len(c[4].split('\n')) for c in cells if c[1]==key and c[3]==81)
        heights.append(max(35, count*9.2+19))
    tops=[];y=221.6
    for height in heights:
        tops.append(y);y+=height+gap
    if y>745:
        raise ValueError('Table is too tall for this page; split it into pages')
    return row_keys,heights,tops,gap

def shape(index, cell, layout):
    x,y,w,h,text,kind=cell
    # Use the original proportions, fitted between the source's 72-pt margins.
    scale=0.60
    left=72+(x-93)*scale;width=w*scale
    keys, heights, tops, gap = layout
    if kind == 'head':
        top=185;height=26.4
    else:
        row=keys.index(y);top=tops[row]
        span=2 if h==168 else (4 if h==342 else 1)
        height=sum(heights[row:row+span])+gap*(span-1)
    fill={'head':'EE3D50','light':'D2D1D1','dark':'808285'}[kind]
    color='FFFFFF' if kind in ('head','dark') else '445460'
    size=8.5 if kind=='head' else 7.5
    line=9.5 if kind=='head' else 9.2
    lines=text.split('\n')
    # Account for the font ascent and the top inset Word/LibreOffice add
    # within VML text boxes; centering line boxes alone places glyphs low.
    inset_top=max(0, (height - len(lines)*line)/2 - 5.3)
    arc=100 if kind == 'head' else (82 if h <= 81 else 38)
    runs=[]
    for i,s in enumerate(lines):
        if i:runs.append('<w:r><w:br/></w:r>')
        runs.append(f'''<w:r><w:rPr><w:rFonts w:ascii="Yekan Bakh" w:hAnsi="Yekan Bakh" w:cs="Yekan Bakh" w:hint="cs"/><w:sz w:val="{round(size*2)}"/><w:szCs w:val="{round(size*2)}"/><w:color w:val="{color}"/><w:rtl/><w:lang w:bidi="fa-IR"/>{'<w:b/><w:bCs/>' if kind=='head' else ''}</w:rPr><w:t xml:space="preserve">{escape(s)}</w:t></w:r>''')
    css=f'position:absolute;margin-left:{left:.2f}pt;margin-top:{top:.2f}pt;width:{width:.2f}pt;height:{height:.2f}pt;z-index:{10+index};mso-position-horizontal-relative:page;mso-position-vertical-relative:page;v-text-anchor:top'
    return parse_xml(f'''<w:pict {NS}><v:roundrect id="roundedTable{index}" style="{css}" arcsize="{arc}%" fillcolor="#{fill}" stroked="f"><v:textbox inset="3pt,0pt,3pt,0pt" style="mso-fit-shape-to-text:f;direction:rtl;mso-direction-alt:rtl"><w:txbxContent><w:p><w:pPr><w:bidi/><w:jc w:val="center"/><w:spacing w:before="{round(inset_top*20)}" w:after="0" w:line="{round(line*20)}" w:lineRule="exact"/></w:pPr>{''.join(runs)}</w:p></w:txbxContent></v:textbox></v:roundrect></w:pict>''')

def main():
    doc=Document(SOURCE);end=doc.paragraphs[-1]._p
    p=doc.add_paragraph();p.paragraph_format.page_break_before=True
    p.paragraph_format.space_before=Pt(0);p.paragraph_format.space_after=Pt(0);p.paragraph_format.line_spacing=Pt(1)
    run=p.add_run();run.font.size=Pt(1)
    layout=row_layout(CELLS)
    for i,cell in enumerate(CELLS):run._r.append(shape(i,cell,layout))
    end.addprevious(p._p)
    doc.save(OUT);print(OUT)

if __name__=='__main__':main()
