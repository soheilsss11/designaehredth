#!/usr/bin/env python3
"""Check preservation of paragraphs, tables, images, links and bookmarks in DOCX.

Usage: python tools/audit_research_report.py SOURCE.docx OUTPUT.docx
An exact match is necessary but not sufficient: this script does not validate
page geometry, visual clipping, footer fields, font availability, or reading
order of the paragraphs outside tables. No document is modified.
"""
from collections import Counter
from hashlib import sha256
from pathlib import Path
from zipfile import ZipFile
import argparse
import json
from lxml import etree

W='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
P='http://schemas.openxmlformats.org/package/2006/relationships'
NS={'w':W,'r':R,'p':P}

def snapshot(path):
    with ZipFile(path) as z:
        root=etree.fromstring(z.read('word/document.xml'))
        # Office alternate-content fallbacks duplicate the same visible object.
        # Compare one branch, not both copies of a cover title or picture.
        for fallback in root.xpath('//*[local-name()="AlternateContent"]/*[local-name()="Fallback"]'):
            fallback.getparent().remove(fallback)
        relationships=etree.fromstring(z.read('word/_rels/document.xml.rels'))
        rel={e.get('Id'):e.get('Target') for e in relationships}
        # Ordinary text containers exclude any containing paragraphs nested in
        # shapes; the leaf paragraph itself is included once.
        paragraphs=[]
        for p in root.xpath('//w:p',namespaces=NS):
            if p.xpath('.//w:p',namespaces=NS):
                continue
            text=''.join(p.xpath('.//w:t/text()',namespaces=NS))
            if text: paragraphs.append(text)
        tables=[]
        for table in root.xpath('/w:document/w:body/w:tbl',namespaces=NS):
            rows=[]
            for tr in table.xpath('./w:tr',namespaces=NS):
                rows.append(['\n'.join(''.join(p.xpath('.//w:t/text()',namespaces=NS))
                                         for p in tc.xpath('./w:p',namespaces=NS))
                             for tc in tr.xpath('./w:tc',namespaces=NS)])
            tables.append(rows)
        images=Counter()
        for blip in root.xpath('//*[local-name()="blip"][@r:embed]',namespaces=NS):
            target=rel.get(blip.get('{%s}embed'%R))
            if target and target.startswith('media/'):
                images[sha256(z.read('word/'+target)).hexdigest()]+=1
        links=Counter()
        for link in root.xpath('//w:hyperlink',namespaces=NS):
            rid=link.get('{%s}id'%R)
            key=rel.get(rid) if rid else '#'+(link.get('{%s}anchor'%W) or '')
            links[key]+=1
        bookmarks=Counter(root.xpath('//w:bookmarkStart/@w:name',namespaces=NS))
        section_text={}
        for name in z.namelist():
            if name.startswith(('word/header','word/footer','word/footnotes','word/endnotes')) and name.endswith('.xml'):
                part=etree.fromstring(z.read(name))
                section_text[name]=''.join(part.xpath('//w:t/text()',namespaces=NS))
        return {'paragraphs':Counter(paragraphs),'tables':tables,'images':images,
                'links':links,'bookmarks':bookmarks,'section_text':section_text,
                'drawing_count':len(root.xpath('//w:drawing',namespaces=NS)),
                'paragraph_count':len(paragraphs)}

def compare(source,output):
    a=snapshot(source);b=snapshot(output)
    def diff(key):
        missing=a[key]-b[key];added=b[key]-a[key]
        return {'missing_total':sum(missing.values()),'added_total':sum(added.values()),
                'missing_examples':[[k,v] for k,v in missing.most_common(5)],
                'added_examples':[[k,v] for k,v in added.most_common(5)]}
    changed=[i+1 for i,(x,y) in enumerate(zip(a['tables'],b['tables'])) if x!=y]
    if len(a['tables'])!=len(b['tables']):changed.extend(range(min(len(a['tables']),len(b['tables']))+1,max(len(a['tables']),len(b['tables']))+1))
    return {'source':str(source),'output':str(output),
            'source_counts':{'nonempty_paragraphs':a['paragraph_count'],'tables':len(a['tables']),
                             'image_uses':sum(a['images'].values()),'hyperlinks':sum(a['links'].values()),
                             'bookmarks':sum(a['bookmarks'].values()),'drawings':a['drawing_count']},
            'paragraphs':diff('paragraphs'),'tables':{'source_count':len(a['tables']),'output_count':len(b['tables']),
                                                       'changed_indices':changed},
            'embedded_images':diff('images'),'hyperlinks':diff('links'),'bookmarks':diff('bookmarks'),
            'source_header_footer_text':a['section_text'], 'output_header_footer_text':b['section_text'],
            'limitations':'Paragraph order outside tables and visual rendering are not checked.'}

def main():
    parser=argparse.ArgumentParser(description=__doc__);parser.add_argument('source',type=Path);parser.add_argument('output',type=Path);args=parser.parse_args()
    result=compare(args.source,args.output); print(json.dumps(result,ensure_ascii=False,indent=2))
    failed=(any(result[k]['missing_total'] or result[k]['added_total'] for k in ('paragraphs','hyperlinks','bookmarks')) or
            result['embedded_images']['missing_total'] or result['tables']['changed_indices'])
    raise SystemExit(1 if failed else 0)
if __name__=='__main__':main()
