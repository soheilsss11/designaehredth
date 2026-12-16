"""Append the second-axis explanation, third-axis title and explanation.

Usage: python tools/build_proposal_pages_15_17.py SOURCE.docx BASE.docx OUT.docx
Source paragraphs 18, 19 and 20 must be B description, 'ج. title', C description.
"""
import sys
import build_pasargad_pages_10_11 as L
import build_proposal_pages_12_14 as P

L.setup(sys.argv[1],sys.argv[2])
P.description_page(18,'۱۰')
P.title_page(19,'ج','۱۱',361.8)
P.description_page(20,'۱۲')
L.doc.core_properties.title='صفحات ۱ تا ۱۷ پیشنهاد'
L.doc.save(sys.argv[3])
