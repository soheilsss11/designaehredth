"""Build the complete, fixed-structure 31-page proposal from structured JSON.

Example:
 python tools/proposal_from_text.py --input examples/proposal-text.json --logo assets/pasargad-mark.png --output out.docx

Fixed structure only; other source layouts and counts need adaptation. See TEMPLATE-fa.md.
"""
import argparse
import io
import json
import re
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
      'overview_paragraph_2','goal_callout','goal_paragraph','theme_1','theme_2','theme_3','closing',
      'situation_heading','situation_intro_1','situation_intro_2','axis_a_title','axis_a_description','axis_b_title',
      'axis_b_description','axis_c_title','axis_c_description','axis_d_title','axis_d_description',
      'situation_conclusion_1','situation_conclusion_2','solution_heading','solution_intro',
      'solution_1_title','solution_1_description','solution_2_title','solution_2_description',
      'solution_3_title','solution_3_description','solution_4_title','solution_4_description',
      'solution_5_title','solution_5_description',
      'examples_heading','examples_intro','example_1','example_1_lesson','example_2','example_2_lesson',
      'example_3','example_3_lesson','harmony_heading','harmony_description',
      'cooperation_heading','cooperation_description','next_step_heading','next_step_description','closing_table')
limits=(70,70,100,65,350,350,380,340,150,150,150,140,65,500,350,54,550,54,550,54,550,54,550,350,350,36,330,55,210,55,210,55,210,55,210,55,210,42,180,210,170,210,170,210,170,42,550,50,350,35,300,250)
for key,limit in zip(keys,limits):
    value=d.get(key)
    if not isinstance(value,str) or not value.strip():raise SystemExit(f'{key}: must be nonempty text')
    if len(value)>limit:raise SystemExit(f'{key}: {len(value)} characters exceeds conservative limit {limit}; manual layout required')
    if key.startswith('theme_') and (':' not in value or len(value.split(':',1)[0])>25):
        raise SystemExit(f'{key}: use a short label followed by a colon and description')
for key,letter in (('axis_a_title','الف'),('axis_b_title','ب'),('axis_c_title','ج'),('axis_d_title','د')):
    if not re.fullmatch(r'\s*'+letter+r'\.\s*\S.*',d[key],re.DOTALL):
        raise SystemExit(f'{key}: must start with {letter}. followed by a title')
# Never silently ignore an extra solution: this staged layout currently supports
# exactly five and needs redesign/pagination for a different count.
extra=[k for k in d if re.fullmatch(r'solution_\d+_(?:title|description)',k) and k not in keys]
if extra:raise SystemExit('This version supports exactly five solutions; unsupported fields: '+', '.join(sorted(extra)))
for i in range(1,6):
    if not re.match(r'^\s*['+'۱۲۳۴۵'[i-1]+str(i)+r']\.\s*\S',d[f'solution_{i}_title']):
        raise SystemExit(f'solution_{i}_title: expected numbered title {i}.')
extra_axes=[k for k in d if re.fullmatch(r'axis_[a-z]+_(?:title|description)',k) and k not in keys]
if extra_axes:raise SystemExit('This version supports exactly four axes; unsupported fields: '+', '.join(sorted(extra_axes)))
extras=[k for k in d if re.fullmatch(r'example_\d+(?:_lesson)?',k) and k not in keys]
if extras:raise SystemExit('This version supports exactly three examples; unsupported fields: '+', '.join(sorted(extras)))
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
                  d['theme_2'],d['theme_3'],d['closing'],d['situation_heading'],d['situation_intro_1'],
                  d['situation_intro_2'],d['axis_a_title'],d['axis_a_description'],d['axis_b_title'],
                  d['axis_b_description'],d['axis_c_title'],d['axis_c_description'],d['axis_d_title'],d['axis_d_description'],d['situation_conclusion_1'],d['situation_conclusion_2'],d['solution_heading'],d['solution_intro'],
                  *[d[f'solution_{i}_{part}'] for i in range(1,6) for part in ('title','description')],
                  d['examples_heading'],d['examples_intro'],d['example_1'],d['example_1_lesson'],d['example_2'],d['example_2_lesson'],d['example_3'],d['example_3_lesson'],d['harmony_heading'],d['harmony_description'],d['cooperation_heading'],d['cooperation_description'],d['next_step_heading'],d['next_step_description']):src.add_paragraph(value)
    src.add_table(rows=1,cols=1).cell(0,0).text=d['metadata']
    src.add_table(rows=1,cols=1).cell(0,0).text=d['closing_table']
    src.save(source_path)
    if a.source_docx:
        original=Document(a.source_docx)
        expected=[d['overview_heading'],d['overview_paragraph_1'],d['overview_paragraph_2'],d['goal_callout'],d['goal_paragraph'],d['theme_1'],d['theme_2'],d['theme_3'],d['closing'],d['situation_heading'],d['situation_intro_1'],
                  d['situation_intro_2'],d['axis_a_title'],d['axis_a_description'],d['axis_b_title'],
                  d['axis_b_description'],d['axis_c_title'],d['axis_c_description'],d['axis_d_title'],d['axis_d_description'],d['situation_conclusion_1'],d['situation_conclusion_2'],d['solution_heading'],d['solution_intro'],
                  *[d[f'solution_{i}_{part}'] for i in range(1,6) for part in ('title','description')],
                  d['examples_heading'],d['examples_intro'],d['example_1'],d['example_1_lesson'],d['example_2'],d['example_2_lesson'],d['example_3'],d['example_3_lesson'],d['harmony_heading'],d['harmony_description'],d['cooperation_heading'],d['cooperation_description'],d['next_step_heading'],d['next_step_description']]
        if (len(original.paragraphs)<51 or [original.paragraphs[i].text for i in range(3,51)] != expected
            or [original.paragraphs[i].text for i in (0,1)] != [d['cover_title'],d['cover_subtitle']]
            or any(p.text.strip() for p in original.paragraphs[51:])
            or len(original.tables)!=2 or len(original.tables[0].rows)!=1 or len(original.tables[0].columns)!=1 or original.tables[0].cell(0,0).text != d['metadata']
            or len(original.tables[1].rows)!=1 or len(original.tables[1].columns)!=1 or original.tables[1].cell(0,0).text != d['closing_table']):
            raise SystemExit('source-docx title, metadata or paragraphs 3–50 do not match the JSON; refusing to alter or drop source text')
        source_path=a.source_docx.resolve()
    subprocess.run([sys.executable,str(ROOT/'tools/build_pasargad_pages_7_9.py'),str(source_path),str(draft),str(base_path)],check=True)
    stage11=tmp/'stage11.docx';stage14=tmp/'stage14.docx'
    subprocess.run([sys.executable,str(ROOT/'tools/build_pasargad_pages_10_11.py'),str(source_path),str(draft),str(stage11)],check=True)
    subprocess.run([sys.executable,str(ROOT/'tools/build_proposal_pages_12_14.py'),str(source_path),str(stage11),str(stage14)],check=True)
    stage17=tmp/'stage17.docx'
    subprocess.run([sys.executable,str(ROOT/'tools/build_proposal_pages_15_17.py'),str(source_path),str(stage14),str(stage17)],check=True)
    compact=tmp/'compact.docx'
    subprocess.run([sys.executable,str(ROOT/'tools/build_proposal_compact_18_25.py'),str(source_path),str(stage17),str(compact)],check=True)
    complete=tmp/'complete.docx'
    subprocess.run([sys.executable,str(ROOT/'tools/build_proposal_remaining_26_32.py'),str(source_path),str(compact),str(complete)],check=True)
    a.output.parent.mkdir(parents=True,exist_ok=True)
    subprocess.run([sys.executable,str(ROOT/'tools/typography_yekan.py'),str(complete),str(a.output)],check=True)
print(f'Built the 31-page fixed-structure proposal: {a.output}. Render and verify before delivery.')
