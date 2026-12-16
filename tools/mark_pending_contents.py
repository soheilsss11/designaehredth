"""Mark the not-yet-laid-out final chapter's contents page as pending."""
import sys
from zipfile import ZipFile
from lxml import etree
W='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
V='urn:schemas-microsoft-com:vml'
n={'w':W,'v':V}
with ZipFile(sys.argv[1]) as src,ZipFile(sys.argv[2],'w') as dst:
    for info in src.infolist():
        data=src.read(info.filename)
        if info.filename=='word/document.xml':
            root=etree.fromstring(data);circle=root.xpath('//*[@id="numbered1704"]')
            if len(circle)!=1:raise ValueError('Missing contents entry')
            parent=circle[0]
            while parent.tag!='{%s}p'%W:parent=parent.getparent()
            hits=[s for s in parent.xpath('.//v:shape|.//v:oval',namespaces=n) if ''.join(s.xpath('.//w:t/text()',namespaces=n))=='۲۵']
            if len(hits)!=1:raise ValueError('Cannot locate pending page number')
            hits[0].xpath('.//w:t',namespaces=n)[0].text='—'
            data=etree.tostring(root,encoding='UTF-8',xml_declaration=True,standalone=True)
        dst.writestr(info,data)
