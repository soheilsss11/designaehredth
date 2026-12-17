"""Set the licensed locally installed Yekan Bakh family and center number badges.

Usage: python tools/typography_yekan.py INPUT.docx OUTPUT.docx
No font files are embedded or redistributed. Works on the OOXML objects already
in the file; it doesn't claim to fix layout or calculate type weights in PDFs.
"""
import re
import sys
from copy import deepcopy
from pathlib import Path
from zipfile import ZipFile
from lxml import etree

W='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
V='urn:schemas-microsoft-com:vml'
R='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
NS={'w':W,'v':V}
def q(ns,name):return '{%s}%s'%(ns,name)
def set_style(style,key,value):
    return re.sub(r'(?:^|;)'+re.escape(key)+r':[^;]*','',style).strip(';')+';'+key+':'+value

def set_badge(el):
    el.set('style',set_style(el.get('style',''),'v-text-anchor','middle'))
    box=el.find(q(V,'textbox'))
    if box is None:return
    box.set('inset','0,0,0,0')
    box.set('style',set_style(box.get('style',''),'mso-fit-shape-to-text','f'))
    for p in box.xpath('.//w:p',namespaces=NS):
        pp=p.find(q(W,'pPr'))
        if pp is None:pp=etree.Element(q(W,'pPr'));p.insert(0,pp)
        for tag,value in (('jc','center'),):
            node=pp.find(q(W,tag))
            if node is None:node=etree.SubElement(pp,q(W,tag))
            node.set(q(W,'val'),value)
        sp=pp.find(q(W,'spacing'))
        if sp is None:sp=etree.SubElement(pp,q(W,'spacing'))
        for tag in ('before','after'):sp.set(q(W,tag),'0')
        for tag in ('line','lineRule'):sp.attrib.pop(q(W,tag),None)
        m=re.search(r'width:([\d.]+)pt',el.get('style',''))
        if m and float(m.group(1))<20:
            # Two-digit contents entries must fit one line inside a 12.81pt badge.
            sp.set(q(W,'line'),'160');sp.set(q(W,'lineRule'),'exact')
            for run in p.xpath('./w:r',namespaces=NS):
                rp=run.find(q(W,'rPr'))
                if rp is None:rp=etree.Element(q(W,'rPr'));run.insert(0,rp)
                for tag in ('sz','szCs'):
                    node=rp.find(q(W,tag))
                    if node is None:node=etree.SubElement(rp,q(W,tag))
                    node.set(q(W,'val'),'16')
                for tag in ('b','bCs'):
                    node=rp.find(q(W,tag))
                    if node is None:node=etree.SubElement(rp,q(W,tag))
                    node.set(q(W,'val'),'1')
        elif m and float(m.group(1))>=20:
            for run in p.xpath('./w:r',namespaces=NS):
                rp=run.find(q(W,'rPr'))
                if rp is None:rp=etree.Element(q(W,'rPr'));run.insert(0,rp)
                pos=rp.find(q(W,'position'))
                if pos is None:pos=etree.SubElement(rp,q(W,'position'))
                pos.set(q(W,'val'),'-4')

src,dst=map(Path,sys.argv[1:3])
with ZipFile(src) as original,ZipFile(dst,'w') as output:
    for entry in original.infolist():
        data=original.read(entry.filename)
        if entry.filename.startswith('word/') and entry.filename.endswith('.xml'):
            try:tree=etree.fromstring(data)
            except etree.XMLSyntaxError:output.writestr(entry,data);continue
            for fonts in tree.xpath('//w:rFonts',namespaces=NS):
                for attr in ('ascii','hAnsi','eastAsia','cs'):fonts.set(q(W,attr),'Yekan Bakh')
                for attr in ('asciiTheme','hAnsiTheme','eastAsiaTheme','cstheme','csTheme'):fonts.attrib.pop(q(W,attr),None)
            if entry.filename=='word/document.xml':
                # For page-number circles generated as an oval plus a separate
                # text shape, combine them into one VML object so centering is
                # relative to the actual circle, not a second positioned box.
                for p in tree.xpath('//w:body/w:p',namespaces=NS):
                    circles=[x for x in p.xpath('.//v:oval',namespaces=NS) if re.search(r'margin-top:546(?:\.\d+)?pt',x.get('style',''))]
                    for circle in circles:
                        if circle.find(q(V,'textbox')) is None:
                            x=re.search(r'margin-left:([\d.]+)pt',circle.get('style',''))
                            if not x:continue
                            for s in p.xpath('.//v:shape[v:textbox]',namespaces=NS):
                                st=s.get('style','');mx=re.search(r'margin-left:([\d.]+)pt',st)
                                txt=''.join(s.xpath('.//w:t/text()',namespaces=NS))
                                if mx and abs(float(mx.group(1))-float(x.group(1)))<0.1 and re.search(r'margin-top:54[89](?:\.\d+)?pt',st) and re.fullmatch(r'[۰-۹0-9]+',txt):
                                    circle.append(deepcopy(s.find(q(V,'textbox'))))
                                    pict=s.getparent();pict.getparent().remove(pict);break
                        set_badge(circle)
                # Small contents badges are also centered within their circles.
                for oval in tree.xpath('//v:oval[v:textbox]',namespaces=NS):
                    t=''.join(oval.xpath('.//w:t/text()',namespaces=NS))
                    if re.fullmatch(r'[۰-۹0-9]+',t):set_badge(oval)
                # LibreOffice constrains an oval's text to an inscribed area;
                # use a wider invisible rectangle for tiny contents numbers.
                for oval in tree.xpath('//v:oval[v:textbox]',namespaces=NS):
                    st=oval.get('style','');m=re.search(r'width:([\d.]+)pt',st)
                    if not m or float(m.group(1))>=20:continue
                    mx=re.search(r'margin-left:([\d.]+)pt',st);my=re.search(r'margin-top:([\d.]+)pt',st)
                    if not (mx and my):continue
                    pict=etree.Element(q(W,'pict'));shape=etree.SubElement(pict,q(V,'shape'))
                    shape.set('type','#_x0000_t202');shape.set('filled','f');shape.set('stroked','f')
                    shape.set('style',f'position:absolute;margin-left:{float(mx.group(1))-4:.2f}pt;margin-top:{float(my.group(1))+1.155:.3f}pt;width:{float(m.group(1))+8:.2f}pt;height:10.50pt;z-index:9000;mso-position-horizontal-relative:page;mso-position-vertical-relative:page;v-text-anchor:middle')
                    box=oval.find(q(V,'textbox'));oval.remove(box);shape.append(box)
                    oval.getparent().getparent().append(pict)
                # Upgrade existing detached contents numbers as well.  Their
                # text rectangles have the same geometric centre as the
                # circle; the optical adjustment was measured in LibreOffice and
                # should also be checked in Word.
                for ident in ('numbered1701','numbered1702','numbered1703','numbered1704'):
                    found=tree.xpath(f'//*[@id="{ident}"]')
                    if len(found)!=1:continue
                    oval=found[0]; st=oval.get('style','')
                    ox=re.search(r'margin-left:([\d.]+)pt',st);oy=re.search(r'margin-top:([\d.]+)pt',st)
                    ow=re.search(r'width:([\d.]+)pt',st);oh=re.search(r'height:([\d.]+)pt',st)
                    if not (ox and oy and ow and oh):continue
                    x,y,w,h=map(lambda m:float(m.group(1)),(ox,oy,ow,oh))
                    parent=oval.getparent().getparent()
                    candidates=[]
                    for el in parent.xpath('./w:pict/v:shape[v:textbox]',namespaces=NS):
                        text=''.join(el.xpath('.//w:t/text()',namespaces=NS));st2=el.get('style','')
                        xx=re.search(r'margin-left:([\d.]+)pt',st2);yy=re.search(r'margin-top:([\d.]+)pt',st2)
                        if xx and yy and re.fullmatch(r'[۰-۹0-9]+',text) and abs(float(xx.group(1))-(x-4))<.5 and abs(float(yy.group(1))-y)<8:candidates.append(el)
                    if len(candidates)!=1:raise ValueError(f'Cannot locate unique contents badge text {ident}')
                    el=candidates[0];css=el.get('style','')
                    for key,value in (('margin-left',f'{x-3.8:.3f}pt'),('margin-top',f'{y+(h-10.5)/2+(-.5 if ident=="numbered1702" else 0):.3f}pt'),('width',f'{w+8:.3f}pt'),('height','10.50pt')):
                        css=set_style(css,key,value)
                    el.set('style',set_style(css,'v-text-anchor','middle'))
                    box=el.find(q(V,'textbox'));box.set('inset','0,0,0,0')
                    for p in box.xpath('.//w:p',namespaces=NS):
                        pp=p.find(q(W,'pPr'));jc=pp.find(q(W,'jc'));jc.set(q(W,'val'),'center')
                        sp=pp.find(q(W,'spacing'));sp.set(q(W,'line'),'160');sp.set(q(W,'lineRule'),'exact')
                        for run in p.xpath('./w:r',namespaces=NS):
                            rp=run.find(q(W,'rPr'))
                            if rp is None:rp=etree.Element(q(W,'rPr'));run.insert(0,rp)
                            for tag,val in (('sz','16'),('szCs','16'),('b','1'),('bCs','1'),('position','-2')):
                                e=rp.find(q(W,tag))
                                if e is None:e=etree.SubElement(rp,q(W,tag))
                                e.set(q(W,'val'),val)
                # About Aroun is regular, not inherited bold; use the same
                # installed Yekan Bakh family as the reference, with explicit
                # regular complex-script formatting for Word as well.
                for ident in ('t1689','t1690','t1691','t1692'):
                    for run in tree.xpath(f'//*[@id="{ident}"]//w:r',namespaces=NS):
                        rp=run.find(q(W,'rPr'))
                        if rp is None:rp=etree.Element(q(W,'rPr'));run.insert(0,rp)
                        for tag,val in (('b','0'),('bCs','0'),('sz','28' if ident=='t1689' else '17'),('szCs','28' if ident=='t1689' else '17')):
                            e=rp.find(q(W,tag))
                            if e is None:e=etree.SubElement(rp,q(W,tag))
                            e.set(q(W,'val'),val)
                # Metadata and column labels are regular, explicitly disabling
                # inherited bold; keep their font family and enlarge page 2.
                for ident in ('t1671','t1708','t1709'):
                    for run in tree.xpath(f'//*[@id="{ident}"]//w:r',namespaces=NS):
                        rp=run.find(q(W,'rPr'))
                        if rp is None:rp=etree.Element(q(W,'rPr'));run.insert(0,rp)
                        attrs=[('b','0'),('bCs','0')]
                        if ident=='t1671':attrs += [('sz','20'),('szCs','20')]
                        for tag,val in attrs:
                            e=rp.find(q(W,tag))
                            if e is None:e=etree.SubElement(rp,q(W,tag))
                            e.set(q(W,'val'),val)
                # Existing literal 1 points to the original visible note; split
                # it into its own superscript run, retaining text and spacing.
                for t in tree.xpath('//*[@id="t1690"]//w:t[contains(text(),"تمام خدمت1")]',namespaces=NS):
                    value=t.text;left,right=value.split('تمام خدمت1',1)
                    t.text=left+'تمام خدمت'
                    run=t.getparent();superrun=deepcopy(run)
                    for child in list(superrun):
                        if child.tag!=q(W,'rPr'):superrun.remove(child)
                    rp=superrun.find(q(W,'rPr'))
                    if rp is None:rp=etree.Element(q(W,'rPr'));superrun.insert(0,rp)
                    va=rp.find(q(W,'vertAlign'))
                    if va is None:va=etree.SubElement(rp,q(W,'vertAlign'))
                    va.set(q(W,'val'),'superscript')
                    st=etree.SubElement(superrun,q(W,'t'));st.text='1'
                    after=deepcopy(run)
                    for child in list(after):
                        if child.tag!=q(W,'rPr'):after.remove(child)
                    at=etree.SubElement(after,q(W,'t'));at.text=right;at.set('{http://www.w3.org/XML/1998/namespace}space','preserve')
                    parent=run.getparent();i=parent.index(run);parent.insert(i+1,superrun);parent.insert(i+2,after)
                # Reference section rows use the Bold (700) face, not Regular.
                for ident in ('t1710','t1711','t1712','t1713'):
                    for el in tree.xpath(f'//*[@id="{ident}"]//w:r',namespaces=NS):
                        rp=el.find(q(W,'rPr'))
                        if rp is None:rp=etree.Element(q(W,'rPr'));el.insert(0,rp)
                        for tag in ('b','bCs'):
                            e=rp.find(q(W,tag))
                            if e is None:e=etree.SubElement(rp,q(W,tag))
                            e.set(q(W,'val'),'1')
                # Match measured PDF roles rather than treating every Persian
                # run as the same weight or size. Word supports regular/bold;
                # the reference's 800 and 950 variable weights are not claimed.
                for el in tree.xpath('//v:shape[v:textbox]',namespaces=NS):
                    st=el.get('style','');text=''.join(el.xpath('.//w:t/text()',namespaces=NS))
                    def at(x,y):
                        mx=re.search(r'margin-left:([\d.]+)pt',st);my=re.search(r'margin-top:([\d.]+)pt',st)
                        return bool(mx and my and abs(float(mx.group(1))-x)<.1 and abs(float(my.group(1))-y)<.1)
                    size=None;bold=False
                    if at(195,84):size=25;bold=True
                    elif at(85,141):bold=True
                    elif at(115,262):size=56;bold=True
                    elif at(160,87):size=25;bold=True
                    elif at(115,274):size=44;bold=True
                    if size is None and not bold:continue
                    for run in el.xpath('.//w:r[.//w:t]',namespaces=NS):
                        rp=run.find(q(W,'rPr'))
                        if rp is None:rp=etree.Element(q(W,'rPr'));run.insert(0,rp)
                        attrs=[]
                        if size is not None:attrs += [('sz',str(size)),('szCs',str(size))]
                        if bold:attrs += [('b','1'),('bCs','1')]
                        for tag,val in attrs:
                            e=rp.find(q(W,tag))
                            if e is None:e=etree.SubElement(rp,q(W,tag))
                            e.set(q(W,'val'),val)
            data=etree.tostring(tree,encoding='UTF-8',xml_declaration=True,standalone=True)
        output.writestr(entry,data)
