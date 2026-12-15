import io, math, unicodedata, sys, statistics, re, difflib
from collections import Counter, defaultdict
import fitz
from docx import Document
from docx.shared import Pt
from docx.oxml import parse_xml
from docx.enum.text import WD_LINE_SPACING
from xml.sax.saxutils import escape

NS='xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
source_path=sys.argv[1] if len(sys.argv)>1 else '.cache/reference.pdf'
f=fitz.open(source_path); doc=Document();sec=doc.sections[0];sec.page_width=Pt(595.276);sec.page_height=Pt(595.276);sec.top_margin=sec.bottom_margin=sec.left_margin=sec.right_margin=Pt(0)
translate=str.maketrans({'Ƽ':'ر','ƽ':'ر','ƭ':'ی','Ƹ':'ی','ƾ':'ز','Ʃ':'ت','Ʋ':'پ','ƿ':'ز','ǀ':'ژ','ƪ':'ث','ǁ':'ژ','ƨ':'پ'})

def textnorm(text):
 return unicodedata.normalize('NFKC',text.translate(translate)).replace('\u0640','')
def clean_pdf_line(raw):
 # Illustrator placed the hierarchical number after the title in the
 # extraction stream. Preserve the reference order (e.g. ۲.۱) and use a dot.
 match=re.search(r'([۰-۹٠-٩0-9]+)ـ([۰-۹٠-٩0-9]+)\s*$',raw)
 if match and re.match(r'^\s*\.',raw):
  title=textnorm(raw[:match.start()]).strip()
  title=re.sub(r'^\.\s*','',title)
  return f'{match.group(1)}.{match.group(2)}. {title}'
 value=textnorm(raw).strip()
 # Illustrator sometimes extracts the closing quote and final punctuation
 # before the opening quote and text, despite their opposite visual placement.
 if value.startswith('«.»'):
  value='»'+value[3:].strip()+'.«'
 elif value.startswith('«') and '»' in value[1:]:
  before, after=value[1:].split('»',1)
  value=before+'»'+after+'«'
 # At the end of a visually justified PDF line, punctuation may have been
 # extracted as the first character. Restore it before joining line fragments.
 if re.match(r'^[.،,:;][^\s]',value) or re.match(r'^[،,][\s]+',value):
  mark=value[0]; value=value[1:].strip()+mark
 return value

def logical_quotes(value):
 # The PDF emits typographic guillemets in visual rather than logical order.
 # Convert source-opening » and source-closing « into logical Persian «…».
 return value.translate(str.maketrans({'»':'«','«':'»'}))

# Match already reconstructed visual text to Illustrator's original Unicode
# paragraph strings. Only close, unambiguous matches are used; unmatched text
# remains the PDF reconstruction rather than guessing missing content.
def normalize_match(value):
 value=unicodedata.normalize('NFKC',value).translate(str.maketrans({'ي':'ی','ك':'ک','ۀ':'ه','ة':'ه','ى':'ی','ـ':'','\u200c':''}))
 return ''.join(c for c in value if c.isalnum())

native_candidates=[]; native_index=defaultdict(set); native_replacements=0
if source_path.lower().endswith('.ai'):
 from extract_ai_stories import extract_stories
 unique=sorted({p.strip() for story in extract_stories(source_path) for p in story.split('\r') if len(p.strip())>3})
 for text in unique:
  key=normalize_match(text)
  if len(key)<12: continue
  index=len(native_candidates);native_candidates.append((key,text))
  for j in range(len(key)-7):native_index[key[j:j+8]].add(index)

def original_text(value):
 global native_replacements
 if not native_candidates or re.match(r'^[۰-۹٠-٩0-9]+\.[۰-۹٠-٩0-9]+\.',value):return value
 key=normalize_match(value)
 if len(key)<12:return value
 votes=Counter(i for j in range(len(key)-7) for i in native_index.get(key[j:j+8],()))
 scored=[]
 def tokens(text):
  text=unicodedata.normalize('NFKC',text).translate(str.maketrans({'ي':'ی','ك':'ک','ۀ':'ه','ة':'ه','ى':'ی','ـ':'','\u200c':' '}))
  return Counter(re.findall(r'\w+',text))
 target_tokens=tokens(value)
 for i,_ in votes.most_common(12):
  candidate,original=native_candidates[i]
  if not .88 <= len(candidate)/len(key) <= 1.13:continue
  sequence=difflib.SequenceMatcher(None,key,candidate,autojunk=False).ratio()
  # Long Arabic/Latin or numeric fragments can be emitted out of visual order.
  # Require strong vocabulary agreement plus a good length match in this case.
  other_tokens=tokens(original)
  token_score=2*sum((target_tokens & other_tokens).values())/max(sum(target_tokens.values())+sum(other_tokens.values()),1)
  score=max(sequence,token_score if len(key)>=100 and token_score>=.92 else 0)
  if score>=.96 or (len(key)>=100 and token_score>=.92):scored.append((score,original))
 if not scored:return value
 scored.sort(key=lambda item:item[0],reverse=True)
 if len(scored)>1 and scored[0][0]-scored[1][0]<.04 and scored[0][1]!=scored[1][1]:return value

 native_replacements+=1
 return ''.join(' ' if ord(c)<32 and c not in '\t\n\r' else c for c in scored[0][1])

def color(c):
 return '#'+''.join(f'{max(0,min(255,round(x*255))):02X}' for x in c[:3]) if c else '#000000'
def style(x,y,w,h,z):
 return f'position:absolute;margin-left:{x:.2f}pt;margin-top:{y:.2f}pt;width:{w:.2f}pt;height:{h:.2f}pt;z-index:{z};mso-position-horizontal-relative:page;mso-position-vertical-relative:page'
def pathshape(d,idx,z,opacity=1,content=None):
 rect=d['rect'];x,y=rect.x0,rect.y0; w=max(rect.width,.1);h=max(rect.height,.1)
 def point(p): return f'{round((p.x-x)*100)},{round((p.y-y)*100)}'
 parts=[];current=None
 for item in d['items']:
  k=item[0]
  if k=='re':
   r=item[1]; a=fitz.Point(r.x0,r.y0);b=fitz.Point(r.x1,r.y0);c=fitz.Point(r.x1,r.y1);e=fitz.Point(r.x0,r.y1)
   parts.extend(['m',point(a),'l',point(b),'l',point(c),'l',point(e),'x']);current=None
  elif k in ('l','c'):
   if current is None or abs(current.x-item[1].x)>.03 or abs(current.y-item[1].y)>.03: parts.extend(['m',point(item[1])])
   parts.extend(['l' if k=='l' else 'c']+[point(q) for q in item[2:]]);current=item[-1]
 if d.get('closePath'):parts.append('x')
 parts.append('e'); path=' '.join(parts)
 if not d['items']:return ''
 fill=d.get('fill');stroke=d.get('color');width=d.get('width') or .25
 inner=''
 if content:
  content.sort(key=lambda line:(line['bbox'][1],-line['bbox'][2]))
  text=original_text(logical_quotes(' '.join(clean_pdf_line(''.join(span['text'] for span in line['spans'])) for line in content)))
  main=max([span for line in content for span in line['spans']],key=lambda item:len(item['text']))
  size=main['size']; cl=f"{main['color']:06X}"; rtl=any('\u0600'<=ch<='\u06ff' for ch in text)
  inner=f'''<v:textbox inset="2pt,0pt,2pt,0pt" style="mso-fit-shape-to-text:f{';direction:rtl;mso-direction-alt:rtl' if rtl else ''}"><w:txbxContent><w:p><w:pPr><w:jc w:val="center"/>{'<w:bidi/>' if rtl else ''}<w:spacing w:before="0" w:after="0" w:line="{round(size*24)}" w:lineRule="exact"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="IRANYekan" w:hAnsi="IRANYekan" w:eastAsia="IRANYekan" w:cs="IRANYekan" w:hint="cs"/><w:sz w:val="{round(size*2)}"/><w:szCs w:val="{round(size*2)}"/><w:color w:val="{cl}"/><w:lang w:val="fa-IR" w:bidi="fa-IR"/>{'<w:rtl/><w:cs/>' if rtl else ''}{'<w:b/><w:bCs/>' if main['flags']&16 else ''}</w:rPr><w:t xml:space="preserve">{escape(text)}</w:t></w:r></w:p></w:txbxContent></v:textbox>'''
 extra=';v-text-anchor:middle' if content else ''
 if len(d['items']) == 1 and d['items'][0][0] == 're':
  return f'<w:pict {NS}><v:rect id="s{idx}" style="{style(x,y,w,h,z)}{extra}" filled="{"t" if fill else "f"}" fillcolor="{color(fill)}" stroked="{"t" if stroke else "f"}" strokecolor="{color(stroke)}" strokeweight="{width:.3f}pt"><v:fill opacity="{opacity:.4f}" />{inner}</v:rect></w:pict>'
 return f'<w:pict {NS}><v:shape id="s{idx}" style="{style(x,y,w,h,z)}{extra}" coordorigin="0,0" coordsize="{max(round(w*100),1)},{max(round(h*100),1)}" path="{path}" filled="{"t" if fill else "f"}" fillcolor="{color(fill)}" stroked="{"t" if stroke else "f"}" strokecolor="{color(stroke)}" strokeweight="{width:.3f}pt"><v:fill opacity="{opacity:.4f}" />{inner}</v:shape></w:pict>'
def textbox(line,idx,z):
 spans=line['spans']; txt=line.get('combined_text') or clean_pdf_line(''.join(s['text'] for s in spans))
 if not txt:return ''
 txt=original_text(logical_quotes(txt))
 x0,y0,x1,y1=line['bbox']; main=max(spans,key=lambda s:len(s['text'])); size=main['size']; cl=f'{main["color"]:06X}'
 # Use the PDF paragraph bounds, with a little room for the new font.
 x=max(0,x0-2); y=max(0,y0-1); width=min(595.276-x,max(x1-x0+5,12))
 leading=line.get('leading',size*1.25)
 height=max(y1-y0+leading*.65,size*1.8)
 bold=bool(main['flags']&16) or size>14; rtl=any('\u0600'<=c<='\u06ff' for c in txt)
 # Only prose gets full justification; labels and headings keep their alignment.
 prose=rtl and (line.get('line_count',1)>1 or (len(txt)>=80 and x1-x0>=220 and size<=12.5))
 # In Word w:jc left means the leading (right-hand) edge when w:bidi is set.
 align='both' if prose else 'left'
 if line.get('cover_title'):
  x=125; width=345; height=max(height, size*2.1); align='center'
 if line.get('toc_row'):
  # Page 5 is a fixed row grid. One common right edge and a fixed height
  # prevent Word's auto-fitting from moving or overlapping adjacent rows.
  x=88.48; width=340; height=20; leading=15; align='left'
 fit='f' if line.get('toc_row') or line.get('cover_title') else 't'
 return f'''<w:pict {NS}><v:shape id="t{idx}" type="#_x0000_t202" style="{style(x,y,width,height,z)}" filled="f" stroked="f"><v:textbox inset="0,0,0,0" style="mso-fit-shape-to-text:{fit}{';direction:rtl;mso-direction-alt:rtl' if rtl else ''}"><w:txbxContent><w:p><w:pPr><w:jc w:val="{align}"/>{'<w:bidi/>' if rtl else ''}<w:spacing w:before="0" w:after="0" w:line="{round(leading*20)}" w:lineRule="exact"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="IRANYekan" w:hAnsi="IRANYekan" w:eastAsia="IRANYekan" w:cs="IRANYekan" w:hint="cs"/><w:sz w:val="{max(2,round(size*2))}"/><w:szCs w:val="{max(2,round(size*2))}"/><w:color w:val="{cl}"/><w:lang w:val="fa-IR" w:bidi="fa-IR"/>{'<w:rtl/><w:cs/>' if rtl else ''}{'<w:b/><w:bCs/>' if bold else ''}</w:rPr><w:t xml:space="preserve">{escape(txt)}</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict>'''

def numbered_circle(d, line, idx, z):
 r=d['rect']; x,y,w,h=r.x0,r.y0,r.width,r.height
 span=max(line['spans'],key=lambda item:len(item['text']))
 text=textnorm(''.join(item['text'] for item in line['spans'])).strip()
 size=span['size']; text_color=f"{span['color']:06X}"
 # Number is actual editable shape text, centered vertically and horizontally.
 css=style(x,y,w,h,z)+';v-text-anchor:middle'
 return f'''<w:pict {NS}><v:oval id="numbered{idx}" style="{css}" fillcolor="{color(d['fill'])}" stroked="f"><v:textbox inset="0,0,0,0" style="mso-fit-shape-to-text:f;direction:rtl;mso-direction-alt:rtl"><w:txbxContent><w:p><w:pPr><w:jc w:val="center"/><w:bidi/><w:spacing w:before="0" w:after="0" w:line="{round(size*24)}" w:lineRule="exact"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="IRANYekan" w:hAnsi="IRANYekan" w:eastAsia="IRANYekan" w:cs="IRANYekan" w:hint="cs"/><w:sz w:val="{round(size*2)}"/><w:szCs w:val="{round(size*2)}"/><w:color w:val="{text_color}"/><w:lang w:val="fa-IR" w:bidi="fa-IR"/><w:rtl/><w:cs/></w:rPr><w:t>{escape(text)}</w:t></w:r></w:p></w:txbxContent></v:textbox></v:oval></w:pict>'''

def match_numbered_circles(drawings, blocks):
 circles=[]
 for i,d in enumerate(drawings):
  r=d['rect']
  if d['fill'] and 10<=r.width<=40 and .88<=r.width/max(r.height,.01)<=1.12 and len(d['items'])>=3 and all(item[0] in ('l','c') for item in d['items']):circles.append((i,d))
 pairs={};used=set()
 for block in blocks:
  if block['type']!=0:continue
  for line in block['lines']:
   text=textnorm(''.join(s['text'] for s in line['spans'])).strip()
   if not text or not all(ch.isdecimal() for ch in text):continue
   r=fitz.Rect(line['bbox']); center=fitz.Point((r.x0+r.x1)/2,(r.y0+r.y1)/2)
   matches=[(i,d) for i,d in circles if center in d['rect'] and i not in pairs]
   if len(matches)==1:
    pairs[matches[0][0]]=line;used.add(id(line))
 return pairs,used

def match_shape_text(drawings, blocks, circle_indices, circle_lines):
 # Assign each line only to the smallest plausible enclosing filled shape.
 # Exclude page backgrounds, very large areas, transparent ornaments, and the
 # already handled numbered circles. Lines in the same shape become one box.
 shapes=[]
 for i,d in enumerate(drawings):
  r=d['rect']; area=r.get_area()
  if i not in circle_indices and d.get('fill') and 100<area<60000 and r.width>10 and r.height>9:
   shapes.append((i,d,area))
 matches={};used=set()
 for block in blocks:
  if block['type']!=0:continue
  for line in block['lines']:
   if id(line) in circle_lines:continue
   text=''.join(s['text'] for s in line['spans']).strip()
   if not text:continue
   rect=fitz.Rect(line['bbox']); area=max(rect.get_area(),1)
   candidates=[]
   for i,d,da in shapes:
    r=d['rect']; overlap=(r & rect).get_area()/area
    if r.width>=rect.width*.9 and r.height>=rect.height*.9 and overlap>=.85:
     candidates.append((da,i))
   if candidates:
    _,idx=min(candidates)
    matches.setdefault(idx,[]).append(line);used.add(id(line))
 return matches,used

def source_blocks(page):
 # MuPDF may merge adjacent table columns into one line (sometimes even into
 # one span). Split at clear horizontal gaps before selecting font size or
 # matching lines to their shapes. Keep contiguous runs, including mixed fonts.
 blocks=page.get_text('rawdict')['blocks']
 for block in blocks:
  if block['type']!=0:continue
  reconstructed=[]
  for line in block['lines']:
   groups=[]; group=[]; previous=None
   sizes=[span['size'] for span in line['spans'] if span.get('chars')]
   split_columns=bool(sizes and max(sizes)-min(sizes) >= .75 and line['bbox'][2]-line['bbox'][0] >= 200)
   for span in line['spans']:
    for char in span.get('chars',[]):
     rect=fitz.Rect(char['bbox'])
     if previous is not None:
      gap=max(0,rect.x0-previous.x1,previous.x0-rect.x1)
      if split_columns and gap>25 and group:
       groups.append(group); group=[]
     group.append((span,char));previous=rect
   if group:groups.append(group)
   for group in groups:
    spans=[]; current=None; rect=None
    for template,char in group:
     if current is None or template is not current[0]:
      item={k:v for k,v in template.items() if k!='chars'}
      item['text']='';item['bbox']=char['bbox']
      spans.append(item);current=(template,item)
     item=current[1]; item['text']+=char['c']
     item['bbox']=tuple(fitz.Rect(item['bbox']) | fitz.Rect(char['bbox']))
     rect=fitz.Rect(char['bbox']) if rect is None else rect | fitz.Rect(char['bbox'])
    if spans:
     new_line=dict(line);new_line['spans']=spans;new_line['bbox']=tuple(rect)
     reconstructed.append(new_line)
  block['lines']=reconstructed
 return blocks

def cover_frame():
 # Editable geometric construction; no page screenshot. The top-right opening,
 # dot and two rounded ends are independently selectable Word shapes.
 shapes=[('roundrect',94,91,407,407,'#FFFFFF',' arcsize="50%"'),
         ('roundrect',115,112,365,365,'#EF4050',' arcsize="42%"'),
         ('rect',430,85,80,77,'#EF4050',''),
         ('oval',410,91,21,21,'#FFFFFF',''),
         ('oval',480,159,21,21,'#FFFFFF',''),
         ('rect',480,169,21,15,'#FFFFFF',''),
         ('oval',456,95,42,42,'#FFFFFF','')]
 result=[]
 for i,(tag,x,y,w,h,fill,extra) in enumerate(shapes):
  result.append(f'<w:pict {NS}><v:{tag} id="coverFrame{i}" style="{style(x,y,w,h,10+i)}" fillcolor="{fill}" stroked="f"{extra}/></w:pict>')
 return result

idx=0;cnt=[0,0,0]
for n,page in enumerate(f):
 p=doc.add_paragraph();p.paragraph_format.page_break_before=n>0;p.paragraph_format.line_spacing_rule=WD_LINE_SPACING.EXACTLY;p.paragraph_format.line_spacing=Pt(1);p.paragraph_format.space_before=Pt(0);p.paragraph_format.space_after=Pt(0)
 run=p.add_run();run.font.size=Pt(1)
 if n==0:
  run._r.append(parse_xml(f'<w:pict {NS}><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype></w:pict>'))
 blocks=source_blocks(page)
 drawings=page.get_drawings()
 numbered,used_lines=match_numbered_circles(drawings,blocks)
 shape_text,shape_lines=match_shape_text(drawings,blocks,numbered,used_lines)
 used_lines |= shape_lines
 for local_index, d in enumerate(drawings):
  if n==0 and local_index==1:
   for frame in cover_frame():run._r.append(parse_xml(frame))
  if n==0 and 1<=local_index<=4:continue
  # The second page contains two form XObjects at 3% opacity. MuPDF's
  # flattened drawing list omits their parent transparency. The first is
  # hidden by the opaque gray rectangle, while the second stays visible.
  if n==1 and 1<=local_index<1659: continue
  opacity=.03 if n==1 and 1660<=local_index<=3317 else 1
  idx+=1; raw=(numbered_circle(d,numbered[local_index],idx,local_index+1) if local_index in numbered else pathshape(d,idx,local_index+1,opacity,shape_text.get(local_index)))
  if raw:run._r.append(parse_xml(raw));cnt[0]+=1
 for image_index, b in enumerate([b for b in blocks if b['type']==1]):
  # On the cover, the second image is an unclipped image nested inside the
  # first masked object, not a separate visible photo.
  if n == 0 and image_index == 1: continue
  rect=fitz.Rect(b['bbox']) & page.rect
  if rect.is_empty: continue
  from PIL import Image
  image=Image.open(io.BytesIO(b['image'])).convert('RGBA')
  if b.get('mask'):
   mask=Image.open(io.BytesIO(b['mask'])).convert('L')
   if mask.size != image.size: mask=mask.resize(image.size)
   image.putalpha(mask)
  output=io.BytesIO();image.save(output,format='PNG');output.seek(0)
  rid,_=doc.part.get_or_add_image(output)
  idx+=1
  raw=f'<w:pict {NS}><v:rect id="im{idx}" style="{style(rect.x0,rect.y0,rect.width,rect.height,6001+image_index)}" stroked="f"><v:imagedata r:id="{rid}" o:title="source image"/></v:rect></w:pict>'
  run._r.append(parse_xml(raw));cnt[1]+=1
 # Illustrator often emits one PDF text object per line. Recombine only
 # adjacent long body lines in the same column, leaving labels and tables alone.
 lines=[line for b in blocks if b['type']==0 for line in b['lines'] if id(line) not in used_lines]
 lines.sort(key=lambda line:(round(line['bbox'][1],1),-line['bbox'][2]))
 groups=[]
 for line in lines:
  x0,y0,x1,y1=line['bbox']; txt=clean_pdf_line(''.join(x['text'] for x in line['spans']))
  span=max(line['spans'],key=lambda x:len(x['text'])); eligible=7<=span['size']<=12.5 and len(txt)>=1 and any('\u0600'<=ch<='\u06ff' for ch in txt)
  chosen=None
  if eligible and groups:
   # Nearby labels in another column must not break a paragraph; search recent
   # groups for the closest line ending at the same right-hand edge.
   candidates=[]
   for g in groups[-20:]:
    last=g[-1]; lx0,ly0,lx1,ly1=last['bbox']; ls=max(last['spans'],key=lambda x:len(x['text']))
    gap=y0-ly0
    groupwidth=max(q['bbox'][2]-q['bbox'][0] for q in g)
    if (g[0].get('_eligible',False) and 8<gap<19 and abs(x1-lx1)<4 and abs(span['size']-ls['size'])<.4 and groupwidth>=125 and lx1-lx0>=groupwidth*.73 and span['color']==ls['color']):
     candidates.append((abs(x1-lx1),gap,g))
   if candidates: chosen=min(candidates,key=lambda c:(c[0],c[1]))[2]
  # This PDF line has a closing quote, a comma and the quoted number
  # extracted in visual fragments. Restore the verified logical sequence.
  if n==92 and 260 < y0 < 263 and '۸۸' in txt:
   line=dict(line)
   line['_corrected_text']='در بازبینی مطالبی مانند نمونه »۸۸ به ۱«، تعریف شاخص ها پیش از مقایسه بررسی می شود. استفاده، بلوغ، بازده و اثر'
  line['_eligible']=eligible
  if chosen is not None: chosen.append(line)
  else: groups.append([line])
 for group in groups:
  first=group[0]
  if len(group)>1:
   box=fitz.Rect(first['bbox'])
   for line in group[1:]: box |= fitz.Rect(line['bbox'])
   first={'bbox':tuple(box),'spans':first['spans'],'combined_text':' '.join(line.get('_corrected_text') or clean_pdf_line(''.join(s['text'] for s in line['spans'])) for line in group),'line_count':len(group),'leading':statistics.median(group[i]['bbox'][1]-group[i-1]['bbox'][1] for i in range(1,len(group)))}
  if n==0 and 350 < first['bbox'][1] < 430:
   first=dict(first); first['cover_title']=True
  if n==4 and len(group)==1 and 194 < first['bbox'][1] < 446 and abs(first['bbox'][2]-428.475)<1 and abs(first['spans'][0]['size']-12)<.2:
   first=dict(first)
   row=round((first['bbox'][1]-194.926)/24.996)
   first['bbox']=(first['bbox'][0],194.926+row*24.996,first['bbox'][2],first['bbox'][3])
   first['toc_row']=True
  # Correct the mixed English/Persian extraction order in the first
  # paragraph of page 4, which the PDF stores out of reading order.
  if n==3 and 190 < first['bbox'][1] < 194:
   first['combined_text']='آرون یک آژانس PR (روابط عمومی) تمام خدمت است که با بهره گیری از مجموعه ای از استراتژی ها و تاکتیک ها، هدف خود را بر پایه ایجاد اعتماد پایدار و ساختن تصویری معتبر و اثرگذار از برندهای شخصی و سازمانی بنا نهاده است.'
  idx+=1;raw=textbox(first,idx,7000)
  if raw:run._r.append(parse_xml(raw));cnt[2]+=1
 if (n+1)%25==0:print('page',n+1,'counts',cnt,flush=True)
doc.core_properties.title='بازسازی قابل ویرایش سند مرجع - نسخه آزمایشی';doc.save('reference-rebuilt-ai-300-pages-v16.docx')
print('done',len(f),cnt,'native text matches',native_replacements)
