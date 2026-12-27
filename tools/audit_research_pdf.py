#!/usr/bin/env python3
"""Audit rendered rounded report cells against the original DOCX.

Usage: python tools/audit_research_pdf.py SOURCE.docx PREVIEW.pdf
Compares per-cell character multisets (not reading order), detects repeated
header shapes, estimates visual centering and lists image/link counts. This
cannot prove typographic fidelity or full accessibility. A zero-width Arabic
combining glyph may be omitted from per-shape geometry despite existing in PDF.
"""
import argparse
import sys,collections,unicodedata,json,pymupdf
from docx import Document
parser=argparse.ArgumentParser(description=__doc__)
parser.add_argument('source');parser.add_argument('pdf');args=parser.parse_args()
D=Document(args.source)
def norm(x):
 s=unicodedata.normalize('NFKC',x).replace('ي','ی').replace('ى','ی').replace('ك','ک')
 return ''.join(str(unicodedata.digit(c)) if c.isdigit() else c for c in s if c.isalnum())
expected=[];heads={}
for ti,t in enumerate(D.tables):
 hdr=[]
 for ri,row in enumerate(t.rows):
  for ci,c in enumerate(row.cells):
   v=collections.Counter(norm(c.text));expected.append((ti,ri,ci,v,c.text))
   if ri==0:hdr.append(v)
 heads[ti]=hdr
pdf=pymupdf.open(args.pdf);got=[];badcenter=[];empty=[];oob=[];bodyempty=[];imgs=[]; links=0
for pi,p in enumerate(pdf):
 raw=p.get_text('rawdict');chars=[c for b in raw['blocks'] if 'lines' in b for l in b['lines'] for s in l['spans'] for c in s['chars'] if c['c'].strip()]
 if not any(50<c['bbox'][1]<785 for c in chars) and pi not in (0,len(pdf)-1):bodyempty.append(pi+1)
 for c in chars:
  x0,y0,x1,y1=c['bbox']
  if x0 < -1 or y0 < -1 or x1>p.rect.width+1 or y1>p.rect.height+1:oob.append((pi+1,c['c'],tuple(round(q,1) for q in c['bbox'])))
 for im in p.get_image_info():
  x0,y0,x1,y1=im['bbox'];w=x1-x0;h=y1-y0
  if 200<w<550 and 90<h<600:imgs.append(pi+1)
 links+=len(p.get_links())
 for dr in p.get_drawings():
  r=dr['rect'];co=dr.get('fill')
  if not(co and ((abs(co[0]-.8235)<.01 and abs(co[1]-.8196)<.01) or(abs(co[0]-.9333)<.01 and abs(co[1]-.2392)<.01) or (abs(co[0]-.5020)<.01 and abs(co[1]-.5098)<.01)) and r.width>10 and r.height>15):continue
  cc=[c for c in chars if r.x0<(c['bbox'][0]+c['bbox'][2])/2<r.x1 and r.y0<(c['bbox'][1]+c['bbox'][3])/2<r.y1]
  text=''.join(c['c'] for c in cc);ct=collections.Counter(norm(text))
  dy=0
  if cc:
   top=min(c['bbox'][1] for c in cc);bottom=max(c['bbox'][3] for c in cc);dy=(top+bottom-r.y0-r.y1)/2
   if abs(dy)>3:badcenter.append((pi+1,round(dy,1),text[:60]))
  got.append((pi+1,ct,text,dy))
i=repeat=0;bad=[];corrections={}
for page,c,txt,dy in got:
 if i>=len(expected):bad.append((page,i,'unexpected',txt[:50]));continue
 ti,ri,ci,w,source=expected[i]
 # detect duplicated repeated table headers on continuation pages
 hdr=heads[ti]
 if c!=w and ri>0 and any(c==v or c==v+v for v in hdr):repeat+=1;continue
 if abs(dy)>1 and c:
  corrections[str(i)]=round(dy,2)
 if c!=w:
  miss=sum((w-c).values());extra=sum((c-w).values())
  bad.append((page,i,ti+1,ri+1,ci+1,miss,extra,source[:60],txt[:60]))
 i+=1
print(json.dumps({'pages':len(pdf),'links':links,'images':len(imgs),'image_pages':imgs,'empty_body_pages':bodyempty,
 'outside_page_characters':len(oob),'outside_page_examples':oob[:10],
 'expected_cells':len(expected),'rendered_shapes':len(got),'matched_position':i,'repeated_headers':repeat,
 'cell_character_mismatches':len(bad),'mismatch_examples':bad[:40],
 'corrections':corrections, 'center_offset_over_3pt':len(badcenter),'center_offset_examples':badcenter[:25]},ensure_ascii=False,indent=2))
