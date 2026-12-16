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
            sp.set(q(W,'line'),'140');sp.set(q(W,'lineRule'),'exact')
            for run in p.xpath('./w:r',namespaces=NS):
                rp=run.find(q(W,'rPr'))
                if rp is None:rp=etree.Element(q(W,'rPr'));run.insert(0,rp)
                for tag in ('sz','szCs'):
                    node=rp.find(q(W,tag))
                    if node is None:node=etree.SubElement(rp,q(W,tag))
                    node.set(q(W,'val'),'14')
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
                    shape.set('style',f'position:absolute;margin-left:{float(mx.group(1))-4:.2f}pt;margin-top:{float(my.group(1))+2.3:.2f}pt;width:{float(m.group(1))+8:.2f}pt;height:12.81pt;z-index:9000;mso-position-horizontal-relative:page;mso-position-vertical-relative:page;v-text-anchor:middle')
                    box=oval.find(q(V,'textbox'));oval.remove(box);shape.append(box)
                    oval.getparent().getparent().append(pict)
            data=etree.tostring(tree,encoding='UTF-8',xml_declaration=True,standalone=True)
        output.writestr(entry,data)
