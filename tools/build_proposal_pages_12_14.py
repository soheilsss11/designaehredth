"""Append the first axis title, its explanation and second axis title.

The Word input must have source paragraphs 15, 16 and 17 in this order:
'الف. title', description, 'ب. title'. No axis is invented or removed.
Usage: python tools/build_proposal_pages_12_14.py SOURCE.docx BASE.docx OUT.docx
"""
import re
import sys
import os
from functools import lru_cache
from pathlib import Path
import build_pasargad_pages_10_11 as L


def split_title(index,letter):
    value=L.src.paragraphs[index].text
    m=re.fullmatch(r'\s*('+letter+r')\.(\s*)(\S.*)',value,flags=re.DOTALL)
    if not m:raise ValueError(f'Paragraph {index} must start with {letter}. followed by a title')
    # Whitespace after the dot belongs to the second text run, preserving the
    # exact original string when the two separately positioned elements join.
    return m.group(1)+'.',m.group(2)+m.group(3)

@lru_cache(maxsize=1)
def measurement_font():
    # Real Arabic shaping rather than character count, preserving joiners and
    # kerning. The local licensed font is not embedded or redistributed.
    try:
        import uharfbuzz as hb
    except ImportError as exc:
        raise RuntimeError('Install uharfbuzz for axis title measurement: pip install uharfbuzz') from exc
    default=Path(__file__).resolve().parents[1]/'font/YekanBakh-Bold.ttf'
    path=Path(os.environ.get('PROPOSAL_YEKAN_BOLD',str(default)))
    if not path.is_file():
        raise RuntimeError(f'Bold Yekan Bakh font required for title measurement: {path}; set PROPOSAL_YEKAN_BOLD to its TTF path')
    face=hb.Face(path.read_bytes());font=hb.Font(face);font.scale=(face.upem,face.upem)
    hb.ot_font_set_funcs(font)
    return hb,font,face.upem


def axis_title_layout(title):
    """Return a one-line text box sized by shaped width, irrespective of axis.

    Word/LibreOffice shaping may differ; leave a conservative allowance and
    fail closed if the title cannot fit, rather than silently clipping it.
    """
    hb,font,upem=measurement_font()
    buf=hb.Buffer();buf.add_str(title);buf.guess_segment_properties();hb.shape(font,buf)
    width=sum(pos.x_advance for pos in buf.glyph_positions)*22/upem
    required=width*1.07+8
    if required<=321:return 115,321
    if required>565:raise ValueError(f'Axis title needs {required:.1f}pt; maximum is 565pt; manual layout required')
    return 15,565


def title_page(index,letter,number,band_x):
    marker,title=split_title(index,letter)
    if len(title)>50:raise ValueError(f'Axis title too long: paragraph {index}; manual pagination required')
    r=L.anchor();L.badge(r,number,538.85)
    # Reference title band continues past the page edge.
    L.paint(r,L.shape('roundrect',band_x,205.3,595.28-band_x+16,57.7,'EF3D50',4,extra='arcsize="55%"'),
            L.shape('rect',0,361.4,431.2,.7,L.RED,3),L.shape('oval',422.3,351.5,17.7,17.7,L.RED,4))
    # Character-specific optical placement follows the differing glyph bounds
    # of الف، ب and ج in the vector reference.
    marker_x={'الف':337.4,'ب':355.2,'ج':360.8,'د':360.8}.get(letter,band_x+10)
    marker_y={'الف':196.2,'ب':187.8,'ج':204.0,'د':194.2}.get(letter,190)
    L.txt(r,marker,marker_x,marker_y,110,52 if letter=='ج' else 86,34 if letter=='ج' else 55.5,'FFFFFF',True,'center',5)
    x,width=axis_title_layout(title)
    L.txt(r,title,x,274,width,67,22,'606161',True,'right',5)

def curve_description(r):
    # Three quarter-circles and straight lines approximate the reference's
    # continuous curve using editable shapes rather than an image of the page.
    for x,y in ((216.655,117.467),(363.165,117.467),(456.18,268.74)):
        L.paint(r,L.shape('roundrect',x,y,93.03,93.03,'FFFFFF',2,stroke=L.RED,extra='arcsize="50%"'))
    # Mask unused three quadrants of each rounded box; then add the straight
    # tangent segments above the masks.
    for x,y,w,h in ((263,115,50,98),(214,163.5,98,50),
                    (361,115,49,98),(361,163.5,98,50),
                    (454,267,98,49),(502.4,267,49,98)):
        L.paint(r,L.shape('rect',x,y,w,h,'FFFFFF',3))
    L.paint(r,L.shape('rect',216.655,163.98,.65,129.67,L.RED,4),
            L.shape('rect',263.17,117.467,146.495,.65,L.RED,4),
            L.shape('rect',455.85,163.98,.65,151.28,L.RED,4),
            L.shape('rect',502.69,361.1,92.6,.65,L.RED,4),
            L.shape('oval',207.79,284.79,17.73,17.73,L.RED,5))

def description_page(index,number):
    if len(L.src.paragraphs[index].text)>550:
        raise ValueError(f'Axis description too long in paragraph {index}; manual pagination required')
    r=L.anchor();L.badge(r,number,31.03);curve_description(r)
    L.txt(r,index,95.8,343.5,262.7,180,8.5,'333333',False,'both',20)

def build(output):
    title_page(15,'الف','۷',321.7)
    description_page(16,'۸')
    title_page(17,'ب','۹',361.8)
    L.doc.core_properties.title='صفحات ۱ تا ۱۴ پیشنهاد';L.doc.save(output)

if __name__ == '__main__':
    L.setup(sys.argv[1],sys.argv[2]);build(sys.argv[3])
