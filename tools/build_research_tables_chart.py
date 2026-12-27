#!/usr/bin/env python3
"""Add a native Word table and editable chart to the separate research sample.

Requires python-docx and python-pptx (only to build OOXML chart + workbook).
The intermediate figures are estimated from the supplied chart, not new data.
"""
from copy import deepcopy
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.shared import Inches, Pt, RGBColor
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_MARKER_STYLE
from pptx.dml.color import RGBColor as PRGB
from pptx.util import Inches as PI, Pt as PP

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / 'research-layout-table-chart-sample.docx'
MONTHS = ['فروردین', 'اردیبهشت', 'خرداد', 'شهریور', 'مهر', 'آبان']
PAPER = [100, 107, 148, 112, 215, 298]
BOOK = [100, 105, 110, 115, 123, 140]
RED = 'EE3D50'

def set_cell(cell, text, header=False):
    cell.text = ''
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd'); shd.set(qn('w:fill'), RED if header else 'FFFFFF'); pr.append(shd)
    margins = OxmlElement('w:tcMar')
    for side in ('top','bottom','left','right'):
        e=OxmlElement('w:'+side);e.set(qn('w:w'),'120');e.set(qn('w:type'),'dxa');margins.append(e)
    pr.append(margins)
    p = cell.paragraphs[0];p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after=Pt(0); p.paragraph_format.space_before=Pt(0)
    bidi=OxmlElement('w:bidi');p._p.get_or_add_pPr().append(bidi)
    r=p.add_run(text);r.font.name='B Zar';r.font.size=Pt(12);r.bold=header
    r.font.color.rgb=RGBColor.from_string('FFFFFF' if header else '333333')
    rpr=r._element.get_or_add_rPr();rf=rpr.rFonts;rf.set(qn('w:cs'),'B Zar')
    sz=OxmlElement('w:szCs');sz.set(qn('w:val'),'24');rpr.append(sz)
    rtl=OxmlElement('w:rtl');rpr.append(rtl)

def make_chart():
    prs=Presentation(); slide=prs.slides.add_slide(prs.slide_layouts[6])
    data=CategoryChartData();data.categories=MONTHS
    data.add_series('کاغذ تحریر',PAPER);data.add_series('میانگین قیمت کتاب',BOOK)
    shape=slide.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS,PI(.1),PI(.1),PI(6.1),PI(3.4),data)
    chart=shape.chart;chart.has_legend=True;chart.legend.position=XL_LEGEND_POSITION.BOTTOM;chart.legend.include_in_layout=False
    chart.legend.font.name='B Zar';chart.legend.font.size=PP(11)
    chart.value_axis.minimum_scale=0;chart.value_axis.maximum_scale=320;chart.value_axis.major_unit=80
    chart.value_axis.tick_labels.font.name='B Zar';chart.value_axis.tick_labels.font.size=PP(10)
    chart.category_axis.tick_labels.font.name='B Zar';chart.category_axis.tick_labels.font.size=PP(10)
    for series, color in zip(chart.series, [(238,61,80),(85,92,103)]):
        series.format.line.color.rgb=PRGB(*color);series.format.line.width=PP(2.5)
        series.marker.style=XL_MARKER_STYLE.CIRCLE;series.marker.size=7
        series.marker.format.fill.solid();series.marker.format.fill.fore_color.rgb=PRGB(*color)
        series.marker.format.line.fill.background()
    buf=BytesIO();prs.save(buf)
    with ZipFile(BytesIO(buf.getvalue())) as z:
        return z.read('ppt/charts/chart1.xml'), z.read('ppt/embeddings/Microsoft_Excel_Sheet1.xlsx')

def add_chart(doc, anchor):
    chartxml, workbook = make_chart()
    package=doc.part.package
    chartpart=Part(PackURI('/word/charts/chart1.xml'), 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',chartxml,package)
    xlsxpart=Part(PackURI('/word/embeddings/chart-data.xlsx'), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',workbook,package)
    rid=chartpart.relate_to(xlsxpart,RT.PACKAGE)
    assert rid == 'rId1', f'unexpected workbook rel {rid}'
    rid=doc.part.relate_to(chartpart, RT.CHART)
    # Inline drawing uses the actual OOXML chart part (with embedded workbook),
    # not a screenshot; Word's Edit Data opens the embedded worksheet.
    markup=f'''<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="5577840" cy="3108960"/><wp:docPr id="888" name="نمودار قابل ویرایش"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="{rid}"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>'''
    anchor.addprevious(parse_xml(markup))

def main():
    doc=Document(ROOT/'research-layout-sample-5-pages.docx')
    paras=doc.paragraphs; end=paras[-1]._p
    heading=deepcopy(paras[5]._p) # a representative source heading
    # Find actual heading and body examples rather than relying on position.
    heading=next(deepcopy(p._p) for p in paras if p.style.name=='Heading 1' and p.text=='مقدمه و بیان مسئله')
    body=next(deepcopy(p._p) for p in paras if p.text.startswith('شهرها برای'))
    def para(template, text, page=False):
        p=deepcopy(template);runs=p.xpath('./w:r[w:t]');runs[0].xpath('./w:t')[0].text=text
        for r in runs[1:]:r.getparent().remove(r)
        if page:p.get_or_add_pPr().insert(0,OxmlElement('w:pageBreakBefore'))
        end.addprevious(p)
    para(heading,'جدول نمونه؛ مقایسه شاخص‌ها',True)
    para(body,'جدول زیر برای نمایش طراحی و ویرایش‌پذیری تهیه شده است. اعداد میانی به‌صورت تقریبی از نمودار ارسالی خوانده شده‌اند و داده آماری قطعی نیستند. مبنا در فروردین برابر ۱۰۰ است.')
    table=doc.add_table(rows=1, cols=3);table.alignment=WD_TABLE_ALIGNMENT.CENTER;table.autofit=False
    table._tbl.tblPr.append(OxmlElement('w:bidiVisual'))
    borders=OxmlElement('w:tblBorders')
    for name in ('top','left','bottom','right','insideH','insideV'):
        b=OxmlElement('w:'+name);b.set(qn('w:val'),'single');b.set(qn('w:sz'),'8' if name in ('top','bottom','left','right') else '5');b.set(qn('w:color'),RED);borders.append(b)
    table._tbl.tblPr.append(borders)
    for cell,txt in zip(table.rows[0].cells,['ماه','شاخص کاغذ تحریر','شاخص میانگین قیمت کتاب']):set_cell(cell,txt,True)
    for m,a,b in zip(MONTHS,PAPER,BOOK):
        row=table.add_row()
        for cell,txt in zip(row.cells,[m,str(a).translate(str.maketrans('0123456789','۰۱۲۳۴۵۶۷۸۹')),str(b).translate(str.maketrans('0123456789','۰۱۲۳۴۵۶۷۸۹'))]):set_cell(cell,txt)
    end.addprevious(table._tbl)
    para(body,'نکته: فاصله‌های زمانی یکسان نیستند و مقادیر میانی صرفاً برای بازسازی نمونه برآورد شده‌اند؛ برای انتشار، داده‌ها باید با منبع اصلی تطبیق داده شوند.')
    para(heading,'بازطراحی نمودار ارسالی',True)
    para(body,'شکاف هزینه و قیمت: کاغذ در تصویر نزدیک به سه برابر شده و شاخص قیمت کتاب به ۱۴۰ رسیده است. نمودار زیر بر اساس تصویر ارسالی و با رنگ‌های قرمز و خاکستری هماهنگ با قالب بازطراحی شده است.')
    add_chart(doc,end)
    para(body,'مبنا: فروردین ۱۴۰۵ = ۱۰۰. اعداد میانی تقریبی‌اند و فاصله بین ماه‌ها یکسان نیست. داده‌های نمودار در فایل Word قابل ویرایش‌اند؛ لطفاً پیش از استفاده نهایی با منبع اصلی کنترل شوند.')
    doc.save(OUT);print(OUT)
if __name__=='__main__':main()
