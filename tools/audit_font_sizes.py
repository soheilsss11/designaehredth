"""Coarse geometry/font-size audit. Usage: python tools/audit_font_sizes.py source.ai output.docx"""
import fitz,re,collections,sys
from zipfile import ZipFile
from lxml import etree
ns={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main','v':'urn:schemas-microsoft-com:vml'}
with ZipFile(sys.argv[2]) as z:r=etree.fromstring(z.read('word/document.xml'))
ps=r.xpath('//w:body/w:p',namespaces=ns);f=fitz.open(sys.argv[1]); diffs=[];count=0;miss=0;multi=[]
for page,(p,ref) in enumerate(zip(ps,f),1):
 lines=[l for b in ref.get_text('dict')['blocks'] if b['type']==0 for l in b['lines'] if ''.join(s['text'] for s in l['spans']).strip()]
 for sh in p.xpath('.//v:shape[v:textbox]|.//v:oval[v:textbox]|.//v:rect[v:textbox]',namespaces=ns):
  sz=sh.xpath('.//w:szCs/@w:val',namespaces=ns)
  if not sz:continue
  d=dict(re.findall(r'(margin-left|margin-top|width|height):(-?[\d.]+)pt',sh.get('style','')))
  if len(d)<4:continue
  x,y,w,h=[float(d[k]) for k in ['margin-left','margin-top','width','height']];box=fitz.Rect(x-4,y-4,x+w+4,y+h+4)
  hit=[]
  for line in lines:
   rect=fitz.Rect(line['bbox']);cx=(rect.x0+rect.x1)/2;cy=(rect.y0+rect.y1)/2
   if box.contains(fitz.Point(cx,cy)):
    for span in line['spans']:
     if span['text'].strip():hit.append((span['size'],len(span['text'])))
  if not hit:miss+=1;continue
  hist=collections.Counter()
  for size,n in hit:hist[round(size*2)/2]+=n
  source=hist.most_common(1)[0][0];out=int(sz[0])/2;count+=1
  if abs(out-source)>.51:diffs.append((page,sh.get('id'),out,source,len(hit), ''.join(sh.xpath('.//w:t/text()',namespaces=ns))[:50]))
  if len(hist)>1:multi.append((page,sh.get('id'),out,dict(hist),''.join(sh.xpath('.//w:t/text()',namespaces=ns))[:40]))
print('Geometry-matched boxes:',count,'unmatched:',miss,'flagged:',len(diffs),'mixed-size candidates:',len(multi))
for row in diffs: print(row)
print('Approximate only: overlapping source lines can cause false flags; mixed-size text is not fully verified.')
