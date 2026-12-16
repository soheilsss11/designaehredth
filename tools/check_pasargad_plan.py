"""Validate proposal page mapping against the original, without rewriting its text."""
import json
import sys
from collections import Counter
from pathlib import Path
from docx import Document
from docx.oxml.ns import qn

root = Path(__file__).resolve().parents[1]
plan = json.loads((root / 'plans/pasargad-dotone-pages.json').read_text())
doc = Document(sys.argv[1])
pages = plan['pages']
assert [p['page'] for p in pages] == list(range(1, len(pages)+1)), 'page sequence'
expected = [i for i,p in enumerate(doc.paragraphs) if p.text.strip()]
actual = [i for page in pages for i in page.get('paragraphs', [])]
assert actual == expected, f'paragraph coverage/order: missing={set(expected)-set(actual)} repeated={Counter(actual)}'
tables = [i for page in pages for i in page.get('tables', [])]
assert sorted(tables) == list(range(len(doc.tables)))
notes = doc.element.body.xpath('.//w:footnoteReference')
assert len(notes) == 1, f'expected one footnote reference; got {len(notes)}'
print(f'Plan covers {len(actual)} nonempty source paragraphs and {len(tables)} tables in order; footnote part must be preserved by the builder.')
