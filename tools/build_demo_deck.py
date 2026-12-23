#!/usr/bin/env python3
"""
사이트의 견본 덱을 만든다. 실제 덱처럼 서식 대부분을 마스터에서 상속받고, 차트, 표, 도형,
연결선, 나타내기 효과, 링크를 하나씩 담는다. 숫자는 모두 지어낸 견본 데이터다.

사용법: python tools/build_demo_deck.py docs/demo/sample-deck.pptx
"""

import sys
from datetime import datetime
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

WIDTH, OLD_WIDTH = 12192000, 9144000
COLORS = {'dk1': '1B1F24', 'lt1': 'FFFFFF', 'dk2': '14342B', 'lt2': 'F3EFE6', 'accent1': '1F6F5C',
          'accent2': 'E07A3F', 'accent3': 'E9B44C', 'accent4': '3D5A80', 'accent5': '8CB369', 'accent6': '9C6644',
          'hlink': '1F6F5C', 'folHlink': '3D5A80'}
THEME = MSO_THEME_COLOR


def restyle_template(deck):
    """기본 4:3 틀을 16:9로 넓히고 색, 글꼴, 제목 정렬을 마스터에서 바꾼다"""
    deck.slide_width = WIDTH
    master = deck.slide_master
    for part in [master] + list(master.slide_layouts):
        for shape in part.shapes:
            if shape.element.find('.//' + qn('a:xfrm')) is not None:
                shape.left, shape.width = (int(v * WIDTH / OLD_WIDTH) for v in (shape.left, shape.width))

    theme_part = next(rel.target_part for rel in master.part.rels.values() if rel.reltype.endswith('/theme'))
    theme = etree.fromstring(theme_part.blob)
    for name, value in COLORS.items():
        slot = theme.find(f'.//{qn("a:clrScheme")}/{qn("a:" + name)}')
        for child in list(slot):
            slot.remove(child)
        etree.SubElement(slot, qn('a:srgbClr')).set('val', value)
    for tag, face in (('a:majorFont', 'Georgia'), ('a:minorFont', 'Arial')):
        theme.find(f'.//{qn(tag)}/{qn("a:latin")}').set('typeface', face)
    theme_part._blob = etree.tostring(theme, xml_declaration=True, encoding='UTF-8', standalone=True)

    title_level = master.element.find(f'.//{qn("p:titleStyle")}/{qn("a:lvl1pPr")}')
    title_level.set('algn', 'l')
    title_level.find(qn('a:defRPr')).set('sz', '3600')
    background = master.background.fill
    background.solid()
    background.fore_color.theme_color = THEME.BACKGROUND_2
    body = master.element.find(f'.//{qn("p:bodyStyle")}')
    for level, size in ((1, '2200'), (2, '1800'), (3, '1600')):
        body.find(f'{qn("a:lvl%dpPr" % level)}/{qn("a:defRPr")}').set('sz', size)


def box(slide, shape_type, x, y, w, h, color=None, text='', size=16, text_color=THEME.BACKGROUND_1):
    shape = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.line.fill.background()
    # 기본 도형 스타일의 그림자를 끈다
    shape.shadow.inherit = False
    if color is None:
        shape.fill.background()
    else:
        shape.fill.solid()
        shape.fill.fore_color.theme_color = color
    frame = shape.text_frame
    frame.word_wrap = True
    frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    frame.text = text
    for paragraph in frame.paragraphs:
        paragraph.alignment = PP_ALIGN.CENTER
        paragraph.font.size = Pt(size)
        paragraph.font.color.theme_color = text_color
    return shape


def note(slide, x, y, w, h, text, size=16, bold=False, color=THEME.TEXT_1):
    frame = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)).text_frame
    frame.word_wrap = True
    for index, line in enumerate(text.split('\n')):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        paragraph.text = line
        paragraph.font.size = Pt(size)
        paragraph.font.bold = bold
        paragraph.font.color.theme_color = color
    return frame


def titled(deck, layout, title):
    slide = deck.slides.add_slide(deck.slide_layouts[layout])
    slide.shapes.title.text = title
    return slide


def cover(deck):
    slide = titled(deck, 0, 'Harbour bike share')
    background = slide.background.fill
    background.gradient()
    background.gradient_angle = 320
    for stop, color in zip(background.gradient_stops, (THEME.TEXT_2, THEME.ACCENT_1)):
        stop.color.theme_color = color
    subtitle = slide.placeholders[1]
    subtitle.text = 'Year one of an invented city programme.\nEvery number in this deck is sample data.'
    for shape, top, size, color in ((slide.shapes.title, 2.2, 54, THEME.BACKGROUND_1),
                                    (subtitle, 3.8, 20, THEME.BACKGROUND_1)):
        shape.left, shape.top, shape.width, shape.height = (Inches(v) for v in (0.9, top, 7.2, 1.3))
        for paragraph in shape.text_frame.paragraphs:
            paragraph.alignment = PP_ALIGN.LEFT
            paragraph.font.size = Pt(size)
            paragraph.font.color.theme_color = color
    for x, y in ((8.6, 3.6), (10.7, 3.6)):
        wheel = box(slide, MSO_SHAPE.OVAL, x, y, 1.9, 1.9)
        wheel.line.color.theme_color = THEME.BACKGROUND_1
        wheel.line.width = Pt(9)
    for x1, y1, x2, y2 in ((9.55, 4.55, 10.2, 3.1), (10.2, 3.1, 11.35, 3.1), (11.35, 3.1, 10.45, 4.55),
                           (10.45, 4.55, 9.55, 4.55), (10.45, 4.55, 10.05, 2.8), (11.65, 4.55, 11.25, 2.7),
                           (11.25, 2.7, 11.75, 2.6), (9.8, 2.8, 10.3, 2.8)):
        bar = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, *(Inches(v) for v in (x1, y1, x2, y2)))
        bar.line.color.theme_color = THEME.ACCENT_2
        bar.line.width = Pt(8)


def style_chart(chart, size=14):
    chart.font.size = Pt(size)
    chart.font.color.theme_color = THEME.TEXT_1


def rides(deck):
    slide = titled(deck, 5, 'Rides doubled once the ferry stop opened')
    data = CategoryChartData()
    data.categories = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug']
    data.add_series('Weekday', (4200, 4600, 5900, 7100, 12400, 13900, 14600, 14100))
    data.add_series('Weekend', (2100, 2300, 3200, 4800, 8800, 10200, 11900, 12300))
    frame = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, *(Inches(v) for v in (0.6, 1.6, 8.3, 5.2)), data)
    chart = frame.chart
    style_chart(chart)
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.TOP
    chart.legend.include_in_layout = False
    chart.plots[0].gap_width = 45
    chart.value_axis.major_gridlines.format.line.color.theme_color = THEME.TEXT_1
    chart.value_axis.maximum_scale = 30000
    box(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 9.4, 1.9, 3.2, 2.0, THEME.ACCENT_1, '21,200\nrides in May', 24)
    note(slide, 9.35, 4.2, 3.3, 2, 'April closed at 11,900. The ferry stop opened on 2 May.', 18)


def fleet(deck):
    slide = titled(deck, 5, 'Where the bikes go')
    data = CategoryChartData()
    data.categories = ['Work', 'Ferry', 'Shops', 'Leisure']
    data.add_series('Trips', (0.38, 0.27, 0.14, 0.21))
    chart = slide.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, *(Inches(v) for v in (0.6, 1.6, 5.2, 5.2)), data).chart
    style_chart(chart)
    chart.has_title = False
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.BOTTOM
    chart.legend.include_in_layout = False
    plot = chart.plots[0]
    plot.has_data_labels = True
    plot.data_labels.show_percentage = True
    plot.data_labels.show_value = False
    plot.data_labels.font.color.theme_color = THEME.BACKGROUND_1

    data = CategoryChartData()
    data.categories = ['Old Quay', 'Market Hall', 'Station', 'Ferry stop']
    data.add_series('Starts per day', (96, 142, 188, 231))
    chart = slide.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, *(Inches(v) for v in (6.3, 1.6, 6.3, 5.2)), data).chart
    style_chart(chart)
    chart.has_legend = False
    chart.value_axis.visible = False
    chart.value_axis.has_major_gridlines = False
    plot = chart.plots[0]
    plot.gap_width = 40
    plot.has_data_labels = True
    plot.data_labels.show_value = True
    plot.series[0].format.fill.solid()
    plot.series[0].format.fill.fore_color.theme_color = THEME.ACCENT_4


def costs(deck):
    slide = titled(deck, 5, 'Costs against the plan')
    rows = [('Item', 'Plan', 'Actual', 'Difference'), ('Bikes and locks', '410,000', '398,000', '-12,000'),
            ('Docking stations', '620,000', '655,000', '+35,000'), ('Maintenance', '180,000', '171,000', '-9,000'),
            ('Total', '1,210,000', '1,224,000', '+14,000')]
    table = slide.shapes.add_table(len(rows) + 1, 4, Inches(0.9), Inches(1.7), Inches(11.5), Inches(3.9)).table
    table.columns[0].width = Inches(4.6)
    for column in range(1, 4):
        table.columns[column].width = Inches(2.3)
    table.cell(0, 0).merge(table.cell(0, 3))
    table.cell(0, 0).text = 'Year one, in euros'
    table.last_row = True
    for r, row in enumerate(rows, 1):
        for c, value in enumerate(row):
            cell = table.cell(r, c)
            cell.text = value
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            paragraph = cell.text_frame.paragraphs[0]
            paragraph.alignment = PP_ALIGN.RIGHT if c else PP_ALIGN.LEFT
            paragraph.font.bold = r in (1, len(rows))
            if c == 3 and value.startswith('+'):
                paragraph.font.color.rgb = RGBColor(0xFF, 0xD9, 0xC4) if r == len(rows) else RGBColor(0xB2, 0x3A, 0x0E)
    note(slide, 0.85, 5.9, 11.5, 0.6, 'Two stations needed new foundations, which the plan had not covered.', 18)


ENTRANCE = '''<p:par xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cTn id="{id}" fill="hold">
<p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="{id1}" fill="hold">
<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par>
<p:cTn id="{id2}" presetID="22" presetClass="entr" presetSubtype="8" fill="hold" grpId="0" nodeType="{trigger}">
<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>
<p:set><p:cBhvr><p:cTn id="{id3}" dur="1" fill="hold"/><p:tgtEl><p:spTgt spid="{shape}"/></p:tgtEl>
<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>
<p:to><p:strVal val="visible"/></p:to></p:set>
<p:animEffect transition="in" filter="wipe(left)"><p:cBhvr><p:cTn id="{id4}" dur="450"/>
<p:tgtEl><p:spTgt spid="{shape}"/></p:tgtEl></p:cBhvr></p:animEffect>
</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>'''


def wipe_in(slide, shapes):
    """클릭할 때마다 도형 하나가 왼쪽에서 닦아내듯 나타난다"""
    timing = etree.fromstring(
        '<p:timing xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:tnLst><p:par>'
        '<p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
        '<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst/></p:cTn>'
        '<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
        '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>'
        '</p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>')
    sequence = timing.find(f'.//{qn("p:seq")}/{qn("p:cTn")}/{qn("p:childTnLst")}')
    for index, shape in enumerate(shapes):
        first = 3 + index * 5
        ids = {'id': first, 'id1': first + 1, 'id2': first + 2, 'id3': first + 3, 'id4': first + 4}
        sequence.append(etree.fromstring(ENTRANCE.format(shape=shape.shape_id, trigger='clickEffect', **ids)))
    slide.element.append(timing)


def repair_loop(deck):
    slide = titled(deck, 5, 'A broken bike is back in two days')
    steps = [('Rider reports it', THEME.ACCENT_1), ('Van collects it', THEME.ACCENT_4),
             ('Workshop fixes it', THEME.ACCENT_2), ('Back at a station', THEME.ACCENT_1)]
    shapes = []
    for index, (label, color) in enumerate(steps):
        shape = box(slide, MSO_SHAPE.PENTAGON if index == 0 else MSO_SHAPE.CHEVRON,
                    0.7 + index * 3.0, 2.0, 3.1, 1.5, color, label, 18)
        shape.adjustments[0] = 0.3
        shapes.append(shape)
    wipe_in(slide, shapes)
    decision = box(slide, MSO_SHAPE.DIAMOND, 5.15, 4.35, 3.0, 1.9, THEME.ACCENT_3, 'Worth\nrepairing?', 16, THEME.TEXT_1)
    parts = box(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 9.5, 4.7, 2.8, 1.2, THEME.TEXT_2, 'Kept for parts', 16)
    arrow = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, 0, 0, 0, 0)
    arrow.begin_connect(decision, 3)
    arrow.end_connect(parts, 1)
    arrow.line.color.theme_color = THEME.TEXT_1
    arrow.line.width = Pt(2.25)
    line = arrow.line._get_or_add_ln()
    etree.SubElement(line, qn('a:tailEnd')).set('type', 'triangle')
    note(slide, 8.3, 4.75, 1, 0.5, 'No', 16)
    note(slide, 0.8, 4.75, 4, 1.2, 'One bike in nine is not worth repairing.', 18)


def next_steps(deck):
    slide = titled(deck, 1, 'What we need from the board')
    frame = slide.placeholders[1].text_frame
    lines = [('Approve six stations on the east bank', 0), ('Two at the hospital, open all night', 1),
             ('Four along the tram line', 1), ('Keep the weekday price for a second year', 0),
             ('Decide on e-bikes in March', 0), ('Trial of 40 bikes, with its own workshop bay', 1)]
    for index, (text, level) in enumerate(lines):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        paragraph.text, paragraph.level = text, level
    back = box(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 9.6, 5.6, 2.8, 0.8, THEME.ACCENT_1, 'Back to the start', 16)
    back.click_action.target_slide = deck.slides[0]


def main():
    target = Path(sys.argv[1])
    deck = Presentation()
    restyle_template(deck)
    for build in (cover, rides, fleet, costs, repair_loop, next_steps):
        build(deck)
    properties = deck.core_properties
    properties.title, properties.author, properties.last_modified_by = 'Harbour bike share (sample data)', '', ''
    properties.created = properties.modified = datetime(2026, 1, 1)
    target.parent.mkdir(parents=True, exist_ok=True)
    deck.save(str(target))
    print(f'Wrote {target}')


if __name__ == '__main__':
    main()
