"""Append reference pages 4–6 to the approved first three pages.

Usage: python tools/build_pasargad_next_pages.py reference-rebuilt.docx output.docx
Reference-rebuilt is a separately constructed editable conversion of dotone.
"""
import re
import sys
from copy import deepcopy
from pathlib import Path
from docx import Document
from docx.oxml.ns import qn
from docx.oxml import parse_xml

root=Path(__file__).resolve().parents[1]
out=Document(root/'pasargad-pages-1-3-v14.docx')
v14=Document(root/'reference-rebuilt-ai-300-pages-v14.docx')
ref=Document(sys.argv[1])
page4=deepcopy(v14.paragraphs[3]._p)
page5=deepcopy(ref.paragraphs[4]._p)
page6=deepcopy(ref.paragraphs[5]._p)

def obj(page, name):
    result=page.xpath(f'.//*[@id="{name}"]')
    if len(result)!=1:raise ValueError(f'Expected exactly one {name}, got {len(result)}')
    return result[0]

def text(el, value):
    nodes=el.xpath('.//*[local-name()="t"]')
    if len(nodes)!=1:raise ValueError('Expected one text element')
    nodes[0].text=value

# Correct erroneous text recovery from reference to the original source
# paragraph, without inventing additional entries.
labels=['مروری کلان','بررسی وضعیت فعلی','راه‌حل چیست؟','مدل پیشنهادی همکاری و نحوه همراهی']
ys=[248.04,291.88,335.72,380.04]
for n,(label,y) in enumerate(zip(labels,ys),1710):
    el=obj(page5,'t'+str(n)); text(el,label)
    el.set('style',re.sub(r'margin-top:[^;]+',f'margin-top:{y:.2f}pt',el.get('style')))
    p=el.xpath('.//*[local-name()="pPr"]')[0]
    jc=p.find(qn('w:jc'))
    if jc is not None:jc.set(qn('w:val'),'left')  # leading edge with bidi
# Word VML bezier paths in this reference disappear or collapse in the local
# renderer. Use native editable circles/lines and a separately embedded logo.
def set_rect(el, fill):
    el.tag='{urn:schemas-microsoft-com:vml}rect'
    for key in ('path','coordsize','coordorigin','strokecolor','strokeweight'):
        el.attrib.pop(key,None)
    for child in list(el):el.remove(child)
    el.set('filled','t');el.set('fillcolor',fill);el.set('stroked','f')

def circle(page, ident):
    el=obj(page,ident);el.tag='{urn:schemas-microsoft-com:vml}oval'
    for key in ('path','coordsize','coordorigin'):el.attrib.pop(key,None)

for page,ident in ((page5,'s1700'),(page6,'s1716')):circle(page,ident)
for page,ident in ((page4,'s1687'),(page5,'s1705'),(page5,'s1706')):
    el=obj(page,ident);set_rect(el,'#FFFFFF')
    el.set('style',re.sub(r'height:[^;]+','height:0.70pt',el.get('style')))
# Replace only the agency mark with an image embedded in the DOCX; it has a
# transparent background and stays individually selectable. Nothing is linked.
logo=obj(page4,'s1688');set_rect(logo,'#EF4050')
with (root/'assets/aroun-round-mark.png').open('rb') as f:rid,_=out.part.get_or_add_image(f)
logo.append(parse_xml(f'<v:imagedata xmlns:v="urn:schemas-microsoft-com:vml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="{rid}"/>'))
# Keep the same right edge while giving the fallback font room on one line.
for page,ident,left,width in ((page4,'t1689',270,118),(page5,'t1707',225,203),(page6,'t1717',140,201)):
    el=obj(page,ident);style=el.get('style')
    style=re.sub(r'margin-left:[^;]+',f'margin-left:{left}pt',style)
    style=re.sub(r'width:[^;]+',f'width:{width}pt',style);el.set('style',style)
for el in (page4,page5,page6):
    out.element.body.insert(len(out.element.body)-1,el)
out.core_properties.title='صفحات ۱ تا ۶ پیشنهاد بانک پاسارگاد'
out.save(sys.argv[2])
