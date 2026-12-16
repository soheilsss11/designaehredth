# Historical layout helper: direct execution is disabled because its old
# pagination included placeholder pages. Use build_proposal_compact_18_25.py.
"""Append three editable, text-free decorative pages from the approved plan.

Usage: python tools/build_proposal_pages_21_23.py SOURCE.docx BASE.docx OUT.docx
These retain the 38-page layout without inventing additional axes or content.
"""
import sys
import build_pasargad_pages_10_11 as L
import build_proposal_pages_18_20 as P


def build(output):
    P.empty_description_page('۱۶')
    P.empty_title_page('۱۷')
    P.empty_description_page('۱۸')
    L.doc.core_properties.title='صفحات ۱ تا ۲۳ پیشنهاد'
    L.doc.save(output)

if __name__ == '__main__':
    raise SystemExit('Obsolete placeholder layout; use tools/build_proposal_compact_18_25.py instead.')
