"""Build the currently supported first nine pages from structured JSON.

Example:
 python tools/proposal_from_text.py --input examples/proposal-text.json --logo assets/pasargad-mark.png --output out.docx

This is a staged tool: it does not yet create pages 10 onward. See TEMPLATE-fa.md.
"""
import argparse
import io
import json
import subprocess
import sys
import tempfile
from pathlib import Path
from PIL import Image
from docx import Document
from docx.oxml.ns import qn

ROOT=Path(__file__).resolve().parents[1]
p=argparse.ArgumentParser(description=__doc__)
p.add_argument('--input',required=True,type=Path)
p.add_argument('--logo',required=True,type=Path,help='transparent PNG logo')
p.add_argument('--source-docx',type=Path,help='optional source to preserve its footnotes and run content')
p.add_argument('--output',required=True,type=Path)
a=p.parse_args()
d=json.loads(a.input.read_text(encoding='utf-8'))
keys=('cover_title','cover_subtitle','metadata','overview_heading','overview_paragraph_1',
      'overview_paragraph_2','goal_callout','goal_paragraph','theme_1','theme_2','theme_3','closing')
limits=(70,70,100,65,350,350,380,340,150,150,150,140)
for key,limit in zip(keys,limits):
    value=d.get(key)
    if not isinstance(value,str) or not value.strip():raise SystemExit(f'{key}: must be nonempty text')
    if len(value)>limit:raise SystemExit(f'{key}: {len(value)} characters exceeds conservative limit {limit}; manual layout required')
    if key.startswith('theme_') and (':' not in value or len(value.split(':',1)[0])>25):
        raise SystemExit(f'{key}: use a short label followed by a colon and description')
if a.logo.suffix.lower() != '.png':raise SystemExit('logo must be a transparent PNG')
image=Image.open(a.logo).convert('RGBA')
if image.getchannel('A').getextrema()[0] != 0:raise SystemExit('logo needs transparency; opaque background is not accepted')
bbox=image.getchannel('A').getbbox()
if not bbox:raise SystemExit('logo contains no visible pixels')
image=image.crop(bbox);buf=io.BytesIO();image.save(buf,format='PNG');buf.seek(0)
base=Document(ROOT/'pasargad-pages-1-6.docx')
body=base.element.body

def shape(ident):
    found=body.xpath(f'.//*[@id="{ident}"]')
    if len(found)!=1:raise SystemExit(f'missing template shape {ident}')
    return found[0]
def put(ident,value):
    ts=shape(ident).xpath('.//*[local-name()="t"]')
    if not ts:raise SystemExit(f'template shape {ident} has no text')
    ts[0].text=value
    for t in ts[1:]:t.text=''
put('t7',d['cover_title']);put('t8',d['cover_subtitle']);put('t1671',d['metadata'])
logo=shape('pasargadLogo');rid,_=base.part.get_or_add_image(buf)
logo.xpath('./*[local-name()="imagedata"]')[0].set(qn('r:id'),rid)
# Fit proportionally in the approved logo area and center it on the same point.
import re
w=min(154.55,176.63*image.width/image.height);h=w*image.height/image.width
x=297.275-w/2;y=248.075-h/2
style=logo.get('style')
for key,val in [('margin-left',x),('margin-top',y),('width',w),('height',h)]:
    style=re.sub(r'(?:^|;)'+key+r':[^;]+','',style).strip(';')+f';{key}:{val:.3f}pt'
logo.set('style',style)
used={e.get(qn('r:id')) for e in body.xpath('.//*[local-name()="imagedata"]')}
for rid,rel in list(base.part.rels.items()):
    if rel.reltype.endswith('/image') and rid not in used:base.part.drop_rel(rid)

with tempfile.TemporaryDirectory(prefix='proposal-') as tmp:
    tmp=Path(tmp); base_path=tmp/'base.docx';source_path=tmp/'source.docx';draft=tmp/'draft.docx'
    base.save(base_path)
    src=Document()
    for value in (d['cover_title'],d['cover_subtitle'],'',d['overview_heading'],d['overview_paragraph_1'],
                  d['overview_paragraph_2'],d['goal_callout'],d['goal_paragraph'],d['theme_1'],
                  d['theme_2'],d['theme_3'],d['closing']):src.add_paragraph(value)
    src.save(source_path)
    if a.source_docx:
        original=Document(a.source_docx)
        expected=[d['overview_heading'],d['overview_paragraph_1'],d['overview_paragraph_2'],d['goal_callout'],d['goal_paragraph'],d['theme_1'],d['theme_2'],d['theme_3'],d['closing']]
        if len(original.paragraphs)<12 or [original.paragraphs[i].text for i in range(3,12)] != expected:
            raise SystemExit('source-docx paragraphs 3–11 do not match the JSON; refusing to alter or drop source text')
        source_path=a.source_docx.resolve()
    subprocess.run([sys.executable,str(ROOT/'tools/build_pasargad_pages_7_9.py'),str(source_path),str(draft),str(base_path)],check=True)
    a.output.parent.mkdir(parents=True,exist_ok=True)
    subprocess.run([sys.executable,str(ROOT/'tools/typography_yekan.py'),str(draft),str(a.output)],check=True)
print(f'Built first nine pages only: {a.output}. Render and verify before delivery.')
