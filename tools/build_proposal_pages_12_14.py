"""Append the first axis title, its explanation and second axis title.

The Word input must have source paragraphs 15, 16 and 17 in this order:
'الف. title', description, 'ب. title'. No axis is invented or removed.
Usage: python tools/build_proposal_pages_12_14.py SOURCE.docx BASE.docx OUT.docx
"""
import re
import sys
import build_pasargad_pages_10_11 as L

L.setup(sys.argv[1],sys.argv[2])

def split_title(index,letter):
    value=L.src.paragraphs[index].text
    m=re.fullmatch(r'\s*('+letter+r')\.(\s*)(\S.*)',value,flags=re.DOTALL)
    if not m:raise ValueError(f'Paragraph {index} must start with {letter}. followed by a title')
    # Whitespace after the dot belongs to the second text run, preserving the
    # exact original string when the two separately positioned elements join.
    return m.group(1)+'.',m.group(2)+m.group(3)

def title_page(index,letter,number,band_x):
    marker,title=split_title(index,letter)
    if len(title)>50:raise ValueError(f'Axis title too long: paragraph {index}; manual pagination required')
    r=L.anchor();L.badge(r,number,538.85)
    # Reference title band continues past the page edge.
    L.paint(r,L.shape('roundrect',band_x,205.3,595.28-band_x+16,57.7,'EF3D50',4,extra='arcsize="55%"'),
            L.shape('rect',0,361.4,431.2,.7,L.RED,3),L.shape('oval',422.3,351.5,17.7,17.7,L.RED,4))
    L.txt(r,marker,band_x+10,190,110,86,55,'FFFFFF',True,'center',5)
    L.txt(r,title,115,274,321,67,20,'606161',True,'right',5)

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

title_page(15,'الف','۷',321.7)
r=L.anchor();L.badge(r,'۸',31.03);curve_description(r)
# Paragraph remains a single editable justified block, with no omission.
if len(L.src.paragraphs[16].text)>550:raise ValueError('Axis description too long for the fixed page; manual pagination required')
L.txt(r,16,95.8,343.5,262.7,180,8.5,'333333',False,'both',20)
title_page(17,'ب','۹',361.8)
L.doc.core_properties.title='صفحات ۱ تا ۱۴ پیشنهاد';L.doc.save(sys.argv[3])
