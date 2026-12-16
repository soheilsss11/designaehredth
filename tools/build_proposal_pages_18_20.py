# Historical layout helper: direct execution is disabled because its old
# pagination included placeholder pages. Use build_proposal_compact_18_25.py.
"""Append axis D's title and description, and one text-free reference design.

Usage: python tools/build_proposal_pages_18_20.py SOURCE.docx BASE.docx OUT.docx
Source paragraphs 21 and 22 contain axis D's title and description. Page 20
retains the selected 38-page plan without inventing a fifth axis or its text.
"""
import sys
import build_pasargad_pages_10_11 as L
import build_proposal_pages_12_14 as P


def empty_title_page(number):
    """Reference title-page ornament, with no invented letter or title."""
    r=L.anchor();L.badge(r,number,538.85)
    L.paint(r,L.shape('roundrect',361.8,205.3,595.28-361.8+16,57.7,'EF3D50',4,extra='arcsize="55%"'),
            L.shape('rect',0,361.4,431.2,.7,L.RED,3),L.shape('oval',422.3,351.5,17.7,17.7,L.RED,4))


def empty_description_page(number):
    """Reference description-page ornament without invented source text."""
    r=L.anchor();L.badge(r,number,31.03);P.curve_description(r)


def build(output):
    P.title_page(21, 'د', '۱۳', 361.8)
    P.description_page(22, '۱۴')
    empty_title_page('۱۵')
    L.doc.core_properties.title='صفحات ۱ تا ۲۰ پیشنهاد'
    L.doc.save(output)

if __name__ == '__main__':
    raise SystemExit('Obsolete placeholder layout; use tools/build_proposal_compact_18_25.py instead.')
