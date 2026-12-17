# Historical layout helper: direct execution is disabled because its old
# pagination included placeholder pages. Use build_proposal_compact_18_25.py.
"""Append the two situation conclusions and the solution chapter divider.

Usage: python tools/build_proposal_pages_24_26.py SOURCE.docx BASE.docx OUT.docx
Source paragraphs 23 and 24 are conclusions; paragraph 25 is the solution
heading. The full numbered heading is scheduled for the following page.
"""
import re
import math
import sys
import build_pasargad_pages_10_11 as L


def conclusion_page(index, number, left_curve):
    if len(L.src.paragraphs[index].text)>350:
        raise ValueError(f'Conclusion paragraph {index} too long; manual pagination required')
    r=L.anchor();L.badge(r,number,31.03 if left_curve else 538.85)
    x=104.63 if left_curve else -510.64
    dotx=297.25 if left_curve else 288.62
    # The outline extends off the page exactly as the reference does. It remains
    # an editable rounded rectangle; no full-page image is used.
    L.paint(r,L.shape('roundrect',x,193.15,1014.16,200.44,'FFFFFF',2,stroke=L.RED,extra='arcsize="100%"'),
            L.shape('oval',dotx,184.28,17.73,17.73,L.RED,5))
    lines=max(1,math.ceil((len(L.src.paragraphs[index].text)+15)/70))
    top=293.37-(13.2+(lines-1)*17.15)/2
    L.txt(r,index,218.65 if left_curve else 120.45,top,262.8,max(40,13.2+(lines-1)*17.15),8.5,'333333',False,'both',20)


def solution_divider(index, number="۲۱"):
    heading=L.src.paragraphs[index].text
    chapter=re.sub(r'^\s*[۰-۹0-9]+\.\s*','',heading).strip()
    if not chapter or len(chapter)>30:raise ValueError('Solution heading too long for divider; manual layout required')
    r=L.anchor()
    L.paint(r,L.shape('rect',0,0,595.28,595.28,'EF3D50',-20),
            L.shape('oval',370.82,278.15,36.78,36.78,'FFFFFF',4))
    L.badge(r,number,538.85)
    L.txt(r,chapter,100,262,261.5,65,28,'FFFFFF',True,'right',5)


def build(output):
    conclusion_page(23,'۱۹',False)
    conclusion_page(24,'۲۰',True)
    solution_divider(25)
    L.doc.core_properties.title='صفحات ۱ تا ۲۶ پیشنهاد'
    L.doc.save(output)

if __name__=='__main__':
    raise SystemExit('Obsolete pagination; use tools/build_proposal_compact_18_25.py instead.')
