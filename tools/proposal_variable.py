"""Assemble a proposal using approved designs and an explicit source map.

The map identifies real paragraph indices, not invented text. Only the common
opening (paragraphs 0-14), pairs of axes/solutions/examples, two conclusions,
and the closing sections described by the map are supported. Anything else is
rejected rather than discarded. Rendering and human layout review are required.
"""
import argparse
import json
import math
import re
import subprocess
import sys
import tempfile
from pathlib import Path
from docx import Document
from proposal_cover import populate_cover
import build_pasargad_pages_10_11 as L
import build_proposal_pages_12_14 as axes
import build_proposal_pages_24_26 as summaries
import build_proposal_compact_18_25 as compact
import build_proposal_remaining_26_32 as ending
from build_pasargad_reference_end_pages import replace_closing

ROOT = Path(__file__).resolve().parents[1]
DIGITS = str.maketrans('0123456789', '۰۱۲۳۴۵۶۷۸۹')

def num(n): return str(n).translate(DIGITS)

def validate(source, m):
    situation_index=m.get('situation_heading', 12)
    expected={'questions':12,'themes-extra':13,'extended-questions':14}.get(m.get('opening_style'))
    if expected is None or situation_index != expected: raise ValueError('Opening style and situation index do not match supported layout')
    unsupported_notes=[i for i,p in enumerate(source.paragraphs)
                       if p._p.xpath('.//w:footnoteReference') and i not in (4,5,situation_index+1)]
    if unsupported_notes:
        raise ValueError(f'Footnotes in unsupported floating paragraphs {unsupported_notes}; manual pagination required')
    used = list(range(situation_index+3))
    for key in ('axes', 'solutions', 'examples'):
        if not isinstance(m.get(key), list) or not m[key]: raise ValueError(f'{key}: nonempty list required')
        for i in m[key]: used.extend((i, i+1))
    details=m.get('solution_details', [])
    if details:
        if len(details)!=len(m['solutions']) or any(not isinstance(group,list) or not group for group in details): raise ValueError('Solution details must match solution count')
        for group in details: used.extend(group)
    for key in ('conclusions',):
        if len(m.get(key, [])) != 2: raise ValueError('Exactly two conclusion paragraphs required')
        used.extend(m[key])
    for section in m.get('extra_sections',[]):
        if (not isinstance(section,dict) or set(section)!={'heading','paragraphs','items'}
            or not isinstance(section['paragraphs'],list) or len(section['paragraphs'])!=2
            or not isinstance(section['items'],list) or not 1<=len(section['items'])<=5):
            raise ValueError('Invalid additional section map')
        used.append(section['heading']);used.extend(section['paragraphs']);used.extend(section['items'])
    for key in ('solution_heading','solution_intro','examples_heading','examples_intro','harmony_heading','harmony_description','cooperation_heading','cooperation_description','next_step_heading','next_step_description'):
        used.append(m[key])
    if any(not isinstance(i, int) or i < 0 or i >= len(source.paragraphs) for i in used): raise ValueError('Invalid paragraph index')
    if len(used) != len(set(used)): raise ValueError('Duplicate mapped source paragraphs')
    missing = [i for i,p in enumerate(source.paragraphs) if p.text.strip() and i not in used]
    if missing: raise ValueError(f'Unmapped source paragraphs: {missing}; manual adaptation required')
    if len(source.tables) != 2 or any(len(t.rows)!=1 or len(t.columns)!=1 for t in source.tables):
        raise ValueError('Expected exactly two one-cell source tables')
    default_letters = ['الف','ب','ج','د','ه','و','ز','ح','ط','ی']
    letters=m.get('axis_letters',default_letters)
    allowed_letters={'الف','ب','پ','ت','ث','ج','چ','ح','خ','د','ذ','ر','ز','ژ','س','ش','ص','ض','ط','ظ','ع','غ','ف','ق','ک','گ','ل','م','ن','و','ه','ی'}
    if (not isinstance(letters,list) or len(letters)<len(m['axes'])
        or ('axis_letters' in m and len(letters)!=len(m['axes']))
        or any(not isinstance(x,str) or x not in allowed_letters for x in letters)
        or len(set(letters))!=len(letters)):
        raise ValueError('Axis letters must be distinct valid Persian labels matching the axes')
    for i, letter in zip(m['axes'],letters):
        if not re.match(r'^\s*'+letter+r'\.\s*\S', source.paragraphs[i].text): raise ValueError(f'Axis {i} must begin with {letter}.')
    if m.get('opening_style') not in ('questions','themes-extra','extended-questions'): raise ValueError('Unsupported opening style; manual adaptation required')
    return letters

def contents(m, solution_number, cooperation_number):
    for ident,index in [('t1710',3),('t1711',m.get('situation_heading',12)),('t1712',m['solution_heading']),('t1713',m['cooperation_heading'])]:
        text = re.sub(r'^\s*[۰-۹0-9]+\.\s*','', L.src.paragraphs[index].text).split(':',1)[0].strip()
        if not text or len(text)>40: raise ValueError(f'Contents title {index} too long')
        shape=L.body.xpath(f'.//*[@id="{ident}"]')[0]
        nodes=shape.xpath('.//*[local-name()="t"]'); nodes[0].text=text
        for node in nodes[1:]: node.text=''
    for ident, value in [('numbered1702',6 if m.get('opening_style')=='extended-questions' else 5),('numbered1703',solution_number),('numbered1704',cooperation_number)]:
        nodes=L.body.xpath(f'.//*[@id="{ident}"]//*[local-name()="t"]')
        if len(nodes)!=1: raise ValueError(f'Contents number not found: {ident}')
        nodes[0].text=num(value)

def solution_intro(m, n):
    if len(L.src.paragraphs[m['solution_intro']].text)>330: raise ValueError('Solution introduction too long')
    r=L.anchor(); L.badge(r,num(n),31.03)
    L.paint(r,L.shape('roundrect',100.1,193.15,395.1,200.44,'FFFFFF',3,stroke=L.RED,extra='arcsize="100%"'),L.shape('rect',0,298.8,100.1,.65,L.RED,3))
    L.txt(r,m['solution_heading'],160,87,335,34,12.5,L.RED,True,'right')
    L.txt(r,m['solution_intro'],170.95,258,253.4,80,8.5,'333333',False,'both')

def solution_pages(m,n):
    # Split real items over as many cards as needed, without a mostly empty
    # extra page when four items can fit safely on each page.
    for start in range(0,len(m['solutions']),4):
        r=L.anchor();L.badge(r,num(n),538.85 if n%2 else 31.03)
        for row,idx in enumerate(m['solutions'][start:start+4]):
            if len(L.src.paragraphs[idx].text)>70 or len(L.src.paragraphs[idx+1].text)>250:
                raise ValueError(f'Solution at paragraph {idx} needs manual layout')
            y=80+row*109
            L.paint(r,L.shape('roundrect',73.1,y+18,346.1,88,'FFFFFF',2,stroke=L.RED,extra='arcsize="35%"'), L.shape('rect',419.2,y+62,176,.65,L.RED,2))
            L.txt(r,idx,95,y,320,24,9.5,L.RED,True,'right')
            L.txt(r,idx+1,91,y+29,313,67,8.5,'333333',False,'both')
        n+=1
    return n

def detailed_solution_pages(m,n):
    for idx,details in zip(m['solutions'],m['solution_details']):
        desc=L.src.paragraphs[idx+1].text
        if len(details)>4 or len(L.src.paragraphs[idx].text)>70 or len(desc)>350 or example_line_count(desc,415)>4:
            raise ValueError('Detailed solution exceeds current layout')
        heights=[]
        for detail in details:
            value=L.src.paragraphs[detail].text
            if len(value)>300:raise ValueError(f'Detail {detail} too long')
            heights.append(max(60,example_line_count(value,381)*17.15+20))
        if 225+sum(heights)+16*(len(heights)-1)>535:
            raise ValueError('Detailed items do not fit on one page; manual pagination required')
        r=L.anchor();L.badge(r,num(n),538.85 if n%2 else 31.03)
        L.txt(r,idx,85,80,425,38,12.5,L.RED,True,'right')
        L.txt(r,idx+1,90,130,415,76,8.5,'333333',False,'both')
        y=225
        for detail,height in zip(details,heights):
            L.paint(r,L.shape('roundrect',79.4,y,424,height,'FFFFFF',3,stroke=L.RED,extra='arcsize="35%"'))
            L.txt(r,detail,100,y+10,381,height-20,8.5,'333333',False,'both')
            y+=height+16
        n+=1
    return n

def example_line_count(value, width=395, size=8.5):
    """Conservative shaped-word estimate for fixed-height editable cards."""
    hb,font,upem=axes.measurement_font()
    def shaped(text):
        buf=hb.Buffer();buf.add_str(text);buf.guess_segment_properties();hb.shape(font,buf)
        return sum(p.x_advance for p in buf.glyph_positions)*size/upem
    limit=width*.88
    lines=0
    for paragraph in value.split('\n'):
        line=''
        for word in paragraph.split():
            # Long URLs have ordinary break opportunities after slashes and
            # hyphens. Preserve the exact source text; only the estimate is split.
            fragments=[x for x in re.split(r'(?<=[/\-])',word) if x]
            for i,fragment in enumerate(fragments):
                if shaped(fragment)>limit:
                    raise ValueError('Example has a word too wide for its card; manual layout required')
                candidate=line+(' ' if line and i==0 else '')+fragment
                if line and shaped(candidate)>limit:
                    lines+=1;line=fragment
                else:line=candidate
        lines+=1
    return lines

def examples_pages(m,n):
    # The reference uses three stacked editable cards. Preserve complete
    # example/lesson paragraphs and paginate after three cards if needed.
    if len(L.src.paragraphs[m['examples_intro']].text)>220: raise ValueError('Examples introduction too long')
    start=0
    while start<len(m['examples']):
        remaining=len(m['examples'])-start
        count=2 if remaining==4 else min(3,remaining)
        r=L.anchor();L.badge(r,num(n),31.03 if n%2==0 else 538.85)
        if start == 0: L.txt(r,m['examples_intro'],74,65,415,55,8.5,'333333',False,'both')
        for row,idx in enumerate(m['examples'][start:start+count]):
            case=L.src.paragraphs[idx].text;lesson=L.src.paragraphs[idx+1].text
            if len(case)>320 or len(lesson)>230 or example_line_count(case)>4 or example_line_count(lesson)>3:
                raise ValueError(f'Example at paragraph {idx} needs manual layout')
            y=119+row*139
            L.paint(r,L.shape('roundrect',60,y,425,134,'FFFFFF',4,stroke=L.RED,extra='arcsize="24%"'))
            L.txt(r,idx,75,y+5,395,70,8.5,'333333',False,'both',8)
            L.txt(r,idx+1,75,y+78,395,51,8.5,'333333',False,'both',8)
        n+=1;start+=count
    return n

def additional_section(section,n):
    """A mapped heading, two source paragraphs and up to five editable cards."""
    paras=section['paragraphs'];items=section['items']
    if len(paras)!=2 or len(items)>5:
        raise ValueError('Additional section requires two paragraphs and up to five items')
    if len(L.src.paragraphs[section['heading']].text)>75:
        raise ValueError('Additional section heading too long')
    for idx in paras:
        if len(L.src.paragraphs[idx].text)>400 or example_line_count(L.src.paragraphs[idx].text,405)>6:
            raise ValueError('Additional section paragraph requires manual pagination')
    r=L.anchor();L.badge(r,num(n),31.03 if n%2==0 else 538.85)
    L.paint(r,L.shape('oval',503,88,17.7,17.7,L.RED,5))
    L.txt(r,section['heading'],105,78,390,42,11,L.RED,True,'right')
    for idx,y in zip(paras,(135,308)):
        L.paint(r,L.shape('roundrect',64,y,450,150,'FFFFFF',2,stroke=L.RED,extra='arcsize="25%"'))
        L.txt(r,idx,84,y+12,410,126,8.5,'333333',False,'both')
    n+=1
    r=L.anchor();L.badge(r,num(n),31.03 if n%2==0 else 538.85)
    for row,idx in enumerate(items):
        value=L.src.paragraphs[idx].text
        if len(value)>180 or example_line_count(value,381)>3:
            raise ValueError('Additional section item requires manual pagination')
        y=65+row*91
        L.paint(r,L.shape('roundrect',79.4,y,424,76,'FFFFFF',2,stroke=L.RED,extra='arcsize="35%"'))
        L.txt(r,idx,100,y+10,381,56,8.5,'333333',False,'both')
    return n+1

def cooperation(m,n):
    heading=L.src.paragraphs[m['cooperation_heading']].text
    chapter=re.sub(r'^\s*[۰-۹0-9]+\.\s*','',heading).strip()
    if len(chapter)>44:raise ValueError('Cooperation title too long')
    r=L.anchor();L.paint(r,L.shape('rect',0,0,595.28,595.28,'EF3D50',-20),L.shape('oval',419,278.15,36.78,36.78,'FFFFFF',4));L.badge(r,num(n),538.85)
    L.txt(r,chapter,120,255,290,105,28,'FFFFFF',True,'right',5)
    n+=1
    coop=L.src.paragraphs[m['cooperation_description']].text
    if len(coop)>650 or example_line_count(coop,357)>8 or len(L.src.paragraphs[m['next_step_description']].text)>300:raise ValueError('Cooperation too long')
    expanded=len(coop)>350
    top=137 if expanded else 147; height=190 if expanded else 107
    r=L.anchor();L.badge(r,num(n),31.03)
    L.paint(r,L.shape('roundrect',76,top,443,height,'FFFFFF',2,stroke=L.RED,extra='arcsize="35%"' if expanded else 'arcsize="100%"'),
            L.shape('rect',206,top+height,.65,377-top-height,L.RED,2),
            L.shape('roundrect',206,354,86,46,'FFFFFF',2,stroke=L.RED,extra='arcsize="50%"'),
            L.shape('rect',205,353,88,24,'FFFFFF',3),L.shape('rect',229,353,65,49,'FFFFFF',3),
            L.shape('rect',206,top+height,.65,377-top-height,L.RED,4),L.shape('rect',229,399,115,.65,L.RED,4),
            L.shape('oval',452,391,17.7,17.7,L.RED,4))
    L.txt(r,m['cooperation_heading'],115,75,360,35,12.5,L.RED,True,'right')
    L.txt(r,m['cooperation_description'],118,150 if expanded else 170,357,165 if expanded else 80,8.5,'333333',False,'both')
    L.txt(r,m['next_step_heading'],340,384,105,35,12.5,L.RED,True,'right')
    L.txt(r,m['next_step_description'],118,440,357,70,8.5,'333333',False,'both')
    ending.final_page()

def build(source_path,logo_path,map_path,output):
    source=Document(source_path);m=json.loads(Path(map_path).read_text(encoding='utf-8'));letters=validate(source,m)
    with tempfile.TemporaryDirectory(prefix='proposal-variable-') as d:
        tmp=Path(d); base=tmp/'base.docx';first=tmp/'first.docx';stage=tmp/'stage.docx';complete=tmp/'complete.docx'
        populate_cover(Document(ROOT/'pasargad-pages-1-6.docx'),source,logo_path).save(base)
        subprocess.run([sys.executable,str(ROOT/'tools/build_pasargad_pages_7_9.py'),str(source_path),str(first),str(base),'--'+m['opening_style']],check=True)
        extended=m['opening_style']=='extended-questions'
        L.setup(source_path,first);L.build(stage,m.get('situation_heading',12),num(7 if extended else 6));L.setup(source_path,stage)
        n=8 if extended else 7
        for idx,letter in zip(m['axes'],letters):
            axes.title_page(idx,letter,num(n),321.7 if letter=='الف' else 361.8);n+=1
            axes.description_page(idx+1,num(n));n+=1
        for j,idx in enumerate(m['conclusions']):summaries.conclusion_page(idx,num(n),bool(j));n+=1
        solution_number=n;summaries.solution_divider(m['solution_heading'],num(n));n+=1
        solution_intro(m,n);n+=1;n=(detailed_solution_pages(m,n) if m.get('solution_details') else solution_pages(m,n))
        ending.label_page(m['examples_heading'],num(n));n+=1;n=examples_pages(m,n)
        for section in m.get('extra_sections',[]):n=additional_section(section,n)
        ending.label_page(m['harmony_heading'],num(n));n+=1;axes.description_page(m['harmony_description'],num(n));n+=1
        contents(m,solution_number,n);cooperation(m,n)
        L.doc.core_properties.title=source.paragraphs[0].text;L.doc.save(complete)
        typeset=tmp/'typeset.docx'
        subprocess.run([sys.executable,str(ROOT/'tools/typography_yekan.py'),str(complete),str(typeset)],check=True)
        result=Document(typeset);replace_closing(result,logo_path);result.save(output)

if __name__=='__main__':
    p=argparse.ArgumentParser(description=__doc__);p.add_argument('source');p.add_argument('logo');p.add_argument('map');p.add_argument('output');a=p.parse_args()
    build(Path(a.source).resolve(),Path(a.logo).resolve(),a.map,a.output)
