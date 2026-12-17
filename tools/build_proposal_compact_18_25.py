"""Build compact, content-led pages 18–25 (four axes, five solutions).

No placeholder axis pages. Source paragraphs 21–36 match the sample input.
Usage: python tools/build_proposal_compact_18_25.py SOURCE BASE_17 OUT
"""
import re
import math
import sys
import build_pasargad_pages_10_11 as L
import build_proposal_pages_12_14 as axes
import build_proposal_pages_24_26 as summaries


def update_contents():
    # Derive chapter labels from this source rather than reusing Pasargad
    # headings for a different customer. The section page numbers are fixed
    # only for this documented, fixed-count 32-page layout.
    for ident,index,cut_colon in [('t1710',3,True),('t1711',12,True),('t1712',25,False),('t1713',47,False)]:
        value=re.sub(r'^\s*[۰-۹0-9]+\.\s*','',L.src.paragraphs[index].text).strip()
        if cut_colon:value=value.split(':',1)[0].strip()
        if not value or len(value)>40:raise ValueError(f'Contents heading {index} is too long; manual layout required')
        found=L.body.xpath(f'.//*[@id="{ident}"]')
        if len(found)!=1:raise ValueError('contents label missing: '+ident)
        ts=found[0].xpath('.//*[local-name()="t"]')
        if not ts:raise ValueError('contents label has no text: '+ident)
        ts[0].text=value
        for t in ts[1:]:t.text=''
    # Badges may be inline or detached, depending on typography stage. Locate
    # their common paragraph and numbered text rectangles by physical position.
    matches=L.body.xpath('.//*[@id="numbered1703"]')
    if len(matches)!=1: raise ValueError('contents badge missing')
    p=matches[0]
    while p.tag!='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}p':p=p.getparent()
    for old,new in [('۲۱','۱۷'),('۲۹','۲۴')]:
        candidates=[s for s in p.xpath('.//*[local-name()="shape" or local-name()="oval"]')
                    if ''.join(s.xpath('.//*[local-name()="t"]/text()'))==old]
        if len(candidates)!=1:raise ValueError('cannot uniquely locate contents number '+old)
        nodes=candidates[0].xpath('.//*[local-name()="t"]');nodes[0].text=new


def polygon(r,pts,fill,z=4):
    # Editable VML freeform with local coordinates (one shape per face).
    x=min(p[0] for p in pts);y=min(p[1] for p in pts)
    w=max(p[0] for p in pts)-x;h=max(p[1] for p in pts)-y
    coords=[(round((a-x)/w*1000),round((b-y)/h*1000)) for a,b in pts]
    path='m'+','.join(map(str,coords[0]))+'l'+','.join(','.join(map(str,p)) for p in coords[1:])+'xe'
    L.paint(r,f'<w:pict {L.NS}><v:shape coordorigin="0,0" coordsize="1000,1000" path="{path}" style="{L.css(x,y,w,h,z)}" fillcolor="#{fill}" stroked="f"/></w:pict>')


def solution_intro():
    if len(L.src.paragraphs[26].text)>330:raise ValueError('solution introduction too long')
    r=L.anchor();L.badge(r,'۱۸',31.03)
    L.paint(r,L.shape('roundrect',100.1,193.15,395.1,200.44,'FFFFFF',3,stroke=L.RED,extra='arcsize="100%"'),L.shape('rect',0,298.8,100.1,.65,L.RED,3))
    # The reference divider does not show the number, so preserve the exact
    # original numbered heading here, as for the situation chapter.
    L.txt(r,25,160,87,335,34,12.5,L.RED,True,'right')
    lines=max(1,math.ceil(len(L.src.paragraphs[26].text)/65))
    top=293.37-(13.2+(lines-1)*17.15)/2
    L.txt(r,26,170.95,top,253.4,max(40,13.2+(lines-1)*17.15),8.5,'333333',False,'both')


def diagram():
    r=L.anchor();L.badge(r,'۱۹',538.85)
    red=['EB97A4','EA6376','EF3D50','D72A44','A91E31']
    for i,(radius,y) in enumerate(zip([42,77,112,147,182],[137,191,247,305,364])):
        cx=297.7;mid=y+radius*.42;bottom=mid+radius*.42;drop=26
        top=[(cx,y),(cx+radius,mid),(cx,bottom),(cx-radius,mid)]
        left=[(cx-radius,mid),(cx,bottom),(cx,bottom+drop),(cx-radius-10,mid+drop)]
        right=[(cx,bottom),(cx+radius,mid),(cx+radius+10,mid+drop),(cx,bottom+drop)]
        polygon(r,left,'D1D3D4',3+(4-i)*3);polygon(r,right,'939598',3+(4-i)*3);polygon(r,top,red[i],4+(4-i)*3)
        L.txt(r,'۱۲۳۴۵'[i],cx+radius+13,mid-4,23,24,14.5,L.RED,True,'center',6)
        L.paint(r,L.shape('rect',0,mid+drop/2, max(1,cx-radius-10),.65,L.RED,2))
    L.paint(r,L.shape('oval',454,290.9,17.73,17.73,L.RED,6),L.shape('rect',471.7,299.5,124,.65,L.RED,3))


def solution_list():
    r=L.anchor();L.badge(r,'۱۹',538.85)
    for i in range(5):
        title=27+2*i;desc=title+1
        if len(L.src.paragraphs[title].text)>55 or len(L.src.paragraphs[desc].text)>210:
            raise ValueError(f'solution {i+1} exceeds page layout limit; manual pagination required')
        y=43+i*96
        L.paint(r,L.shape('roundrect',73.1,y+19,346.1,63,'FFFFFF',2,stroke=L.RED,extra='arcsize="55%"'),L.shape('rect',419.2,y+50,176,.65,L.RED,2))
        L.txt(r,title,110,y,304,18,9,L.RED,True,'right')
        L.txt(r,desc,87,y+25,315,52,8.5,'333333',False,'both')


def build(output):
    update_contents()
    axes.title_page(21,'د','۱۳',361.8);axes.description_page(22,'۱۴')
    summaries.conclusion_page(23,'۱۵',False);summaries.conclusion_page(24,'۱۶',True);summaries.solution_divider(25,'۱۷')
    solution_intro();solution_list()
    L.doc.core_properties.title='پیشنهاد پاسارگاد — صفحات ۱ تا ۲۴'
    L.doc.save(output)

if __name__=='__main__':
    L.setup(sys.argv[1],sys.argv[2]);build(sys.argv[3])
