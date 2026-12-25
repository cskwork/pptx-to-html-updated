"""견본 덱을 끝까지 변환해 사용자가 받는 파일을 검사한다"""

import html
import io
import json
import re
import shutil
import subprocess
import sys
import zipfile
from html.parser import HTMLParser
from pathlib import Path

import pytest
from fontTools.fontBuilder import FontBuilder
from fontTools.pens.ttGlyphPen import TTGlyphPen
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Emu, Inches, Pt

from browser_entry import convert_for_browser
from bundle import build_single_file
from convert_pptx_to_html_v2 import EnhancedPPTXToHTMLV2, InputError, check_presentation
from theme import Theme, hex_color
from xml_helpers import xml

ROOT = Path(__file__).resolve().parent.parent
SAMPLE = ROOT / 'docs' / 'demo' / 'sample-deck.pptx'
SCRIPT = ROOT / 'scripts' / 'convert_pptx_to_html_v2.py'


class Attributes(HTMLParser):
    def __init__(self, markup):
        super().__init__()
        self.found = []
        self.feed(markup)

    def handle_starttag(self, tag, attrs):
        self.found.append((tag, dict(attrs)))

    def values(self, name):
        return [attrs[name] for _, attrs in self.found if name in attrs]


@pytest.fixture(scope='module')
def converted(tmp_path_factory):
    output = tmp_path_factory.mktemp('deck')
    converter = EnhancedPPTXToHTMLV2(SAMPLE, output)
    return converter, converter.convert()


@pytest.fixture(scope='module')
def page(converted):
    return Attributes(converted[1].read_text(encoding='utf-8'))


def test_every_slide_converts_without_a_warning(converted):
    converter, html_path = converted
    assert html_path.name == 'sample-deck.html'
    assert converter.logger.stats['errors'] == []
    assert converter.logger.stats['warnings'] == []
    assert html_path.read_text(encoding='utf-8').count('<section class="slide') == 6


def test_charts_reach_the_page_with_their_data(page):
    configs = [json.loads(value) for value in page.values('data-chart-config')]
    assert [config['type'] for config in configs] == ['bar', 'doughnut', 'bar']
    assert configs[0]['data']['datasets'][0]['data'][4] == 12400


def test_axis_titles_are_in_the_table_of_a_chart_too_small_to_show_them(tmp_path):
    units = 'Revenue in thousands of euros, before tax & after returns, all regions'
    deck = Presentation()
    data = CategoryChartData()
    data.categories = ['North', 'South']
    data.add_series('2025', [4, 3])
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    chart = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, 0, 0, Inches(3), Inches(2), data).chart
    chart.has_title = False
    for axis, title in ((chart.category_axis, 'Region'), (chart.value_axis, units)):
        axis.axis_title.text_frame.text = title
    deck.save(tmp_path / 'units.pptx')
    page = EnhancedPPTXToHTMLV2(tmp_path / 'units.pptx', tmp_path / 'out').convert().read_text(encoding='utf-8')
    caption = page[page.index('<caption>'):page.index('</caption>')]
    assert html.unescape(caption) == ('<caption><span>Column chart</span><span>Horizontal axis: Region</span>'
                                      f'<span>Vertical axis: {units}</span>')


def test_title_takes_its_place_and_size_from_the_master(converted):
    slide = converted[1].read_text(encoding='utf-8').split('<section class="slide')[2]
    title = slide[:slide.rindex('Rides doubled')]
    width = float(re.findall(r'width: ([\d.]+)px', title)[-1])
    assert width > 900
    assert title.rstrip().endswith('">') and 'font-size: 36pt' in title


def test_merged_table_cell_spans_the_row(page):
    cells = [attrs for tag, attrs in page.found if tag in ('td', 'th') and attrs.get('colspan')]
    assert [cell['colspan'] for cell in cells] == ['4']


def test_animations_and_slide_links_are_connected(page):
    animated = [style for style in page.values('style') if '--anim-name: ppt-wipe' in style]
    assert len(animated) == 4
    assert page.values('data-goto') == ['1']


def test_page_needs_nothing_from_the_internet(converted):
    folder = converted[1].parent
    markup = converted[1].read_text(encoding='utf-8')
    assert not re.search(r'(src|href)="https?:', markup)
    for reference in re.findall(r'<script src="([^"]+)"', markup):
        assert (folder / reference).is_file()


def test_ids_are_unique_across_slides(page):
    ids = page.values('id')
    assert len(ids) == len(set(ids))


def rewrite(deck, change, extra=None):
    """견본 덱의 파트를 change(이름, 내용)로 바꿔 새 덱을 만든다"""
    with zipfile.ZipFile(SAMPLE) as source, zipfile.ZipFile(deck, 'w') as target:
        for name in source.namelist():
            target.writestr(name, change(name, source.read(name)))
        for name, data in (extra or {}).items():
            target.writestr(name, data)
    return deck


@pytest.mark.parametrize('part, tag, attribute', [
    ('ppt/slides/slide', 'p:cNvPr', 'id'), ('ppt/slides/slide', 'p:cNvPr', 'descr'), ('ppt/slides/slide', 'a:srgbClr', 'val'),
    ('ppt/slides/slide', 'a:latin', 'typeface'), ('ppt/theme/theme', 'a:srgbClr', 'val'),
    ('ppt/theme/theme', 'a:sysClr', 'lastClr'), ('ppt/theme/theme', 'a:latin', 'typeface'),
])
def test_values_from_the_deck_cannot_add_markup(tmp_path, part, tag, attribute):
    hostile = '&quot;\'&gt;&lt;/style&gt;&lt;/script&gt;&lt;injected&gt;'

    def poison(name, data):
        if not name.startswith(part) or not name.endswith('.xml'):
            return data
        return re.sub(f'(<{tag} [^>]*?{attribute}=")[^"]*', lambda m: m.group(1) + hostile, data.decode('utf-8'))

    page = EnhancedPPTXToHTMLV2(rewrite(tmp_path / 'deck.pptx', poison), tmp_path / 'out').convert()
    assert page is not None
    assert '<injected>' not in page.read_text(encoding='utf-8') + build_single_file(page)


def test_name_inside_an_embedded_font_cannot_add_markup(tmp_path):
    font = FontBuilder(1000)
    font.setupGlyphOrder(['.notdef'])
    font.setupCharacterMap({})
    font.setupGlyf({'.notdef': TTGlyphPen(None).glyph()})
    font.setupHorizontalMetrics({'.notdef': (500, 0)})
    font.setupHorizontalHeader()
    font.setupNameTable({'familyName': "x'}</style><injected>", 'styleName': 'Regular'})
    font.setupOS2()
    font.setupPost()
    data = io.BytesIO()
    font.save(data)
    relation = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
    deck = rewrite(tmp_path / 'deck.pptx', lambda name, content: content, {
        'ppt/fontTable.xml': '<a:fonts xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' + relation
                             + '><a:font typeface="x"><a:embedRegular r:id="rId1" id="k"/></a:font></a:fonts>',
        'ppt/_rels/fontTable.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                                        '<Relationship Id="rId1" Type="font" Target="fonts/f.ttf"/></Relationships>',
        'ppt/fonts/f.ttf': data.getvalue()})
    page = build_single_file(EnhancedPPTXToHTMLV2(deck, tmp_path / 'out').convert())
    assert "font-family: 'xstyleinjected'" in page and 'data:font/woff' in page
    assert '<injected>' not in page


def test_fonts_embedded_by_powerpoint_are_named_in_the_report(tmp_path):
    fonts = (b'<p:embeddedFontLst><p:embeddedFont><p:font typeface="Krona One"/></p:embeddedFont>'
             b'<p:embeddedFont><p:font typeface="Roboto"/></p:embeddedFont></p:embeddedFontLst></p:presentation>')
    deck = rewrite(tmp_path / 'deck.pptx', lambda name, data: (
        data.replace(b'</p:presentation>', fonts) if name == 'ppt/presentation.xml' else data))
    converter = EnhancedPPTXToHTMLV2(deck, tmp_path / 'out')
    converter.convert()
    assert [w for w in converter.logger.stats['warnings'] if 'Krona One, Roboto' in w and not w.startswith('[Slide')]


def test_unsupported_shape_is_reported_with_its_slide(tmp_path):
    deck = rewrite(tmp_path / 'deck.pptx', lambda name, data: (
        re.sub(rb'prst="[^"]+"', b'prst="sun"', data) if name == 'ppt/slides/slide5.xml' else data))
    converter = EnhancedPPTXToHTMLV2(deck, tmp_path / 'out')
    converter.convert()
    assert [w for w in converter.logger.stats['warnings'] if w.startswith('[Slide 5] Shape "sun"')]


def test_only_six_digit_colours_reach_the_page():
    assert hex_color('1a2B3c') == '#1a2B3c'
    assert [hex_color(value) for value in ('red', '12345', '123456">', '', None)] == ['#000000'] * 5
    theme = Theme(xml('<a:theme><a:themeElements><a:clrScheme><a:hlink><a:srgbClr val="x&quot;&gt;"/></a:hlink>'
                      '</a:clrScheme></a:themeElements></a:theme>'))
    assert theme.scheme['hlink'] == '#0563C1'


def test_table_style_fill_may_point_at_the_theme(tmp_path):
    converter = EnhancedPPTXToHTMLV2(SAMPLE, tmp_path)
    converter.theme_colors = Theme().colors()
    converter.theme_line_widths = [2.0]
    style = xml('<a:tblStyle><a:firstRow><a:tcTxStyle><a:schemeClr val="bg1"/></a:tcTxStyle><a:tcStyle>'
                '<a:tcBdr><a:bottom><a:lnRef idx="1"><a:schemeClr val="accent2"/></a:lnRef></a:bottom></a:tcBdr>'
                '<a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef></a:tcStyle></a:firstRow></a:tblStyle>')
    cell = converter._resolve_table_cell_style(style, {'firstRow': True}, 0, 0, 2, 1)
    assert cell['color'] == '#FFFFFF'
    assert (cell['fill']['type'], cell['fill']['color']) == ('solid', '#4472C4')
    assert cell['borders']['bottom'] == {'width': 2.0, 'color': '#ED7D31', 'style': 'solid'}


def test_smartart_text_keeps_its_own_box(tmp_path):
    converter = EnhancedPPTXToHTMLV2(SAMPLE, tmp_path)
    dsp = converter.ns['dsp']
    shape = xml(f'<d:sp xmlns:d="{dsp}"><d:spPr><a:xfrm><a:off x="100000" y="100000"/><a:ext cx="1000000" cy="1000000"/></a:xfrm></d:spPr>'
                '<d:txXfrm><a:off x="600000" y="100000"/><a:ext cx="500000" cy="500000"/></d:txXfrm></d:sp>')
    box = converter._diagram_text_transform(shape, shape[0])
    assert [round(box[key], 3) for key in ('offset_x', 'offset_y', 'width_ratio', 'height_ratio')] == [0.25, -0.25, 0.5, 0.5]


@pytest.mark.parametrize('kind', ['rectangle', 'text box', 'picture'])
def test_line_width_does_not_change_the_box_of_the_content(tmp_path, kind):
    """선은 글과 그림이 쓰는 자리를 줄이지 않고, 가장자리 가운데에 따로 그려진다"""
    widths = [0, 1, 6, 12]
    deck = Presentation()
    picture = next((ROOT / 'docs').glob('*.png'))
    for points in widths:
        shapes = deck.slides.add_slide(deck.slide_layouts[6]).shapes
        place = Inches(1), Inches(1), Inches(3), Inches(1)
        if kind == 'picture':
            shape = shapes.add_picture(str(picture), *place)
        else:
            shape = shapes.add_shape(1, *place) if kind == 'rectangle' else shapes.add_textbox(*place)
            shape.text_frame.text = 'Orders shipped in March 2026'
        if points:
            shape.line.color.rgb, shape.line.width = RGBColor(200, 60, 40), Pt(points)
        else:
            shape.line.fill.background()
    deck.save(tmp_path / 'lines.pptx')

    page = EnhancedPPTXToHTMLV2(tmp_path / 'lines.pptx', tmp_path / 'out').convert().read_text(encoding='utf-8')
    slides = re.findall(r'<section.*?</section>', page, re.S)
    edges = [re.findall(r'<span class="ppt-edge" style="([^"]*)"></span>', slide) for slide in slides]
    assert edges == [[] if not points else
                     [f'inset: -{points * 2 / 3:.2f}px; border: {points * 4 / 3:.2f}px solid #C83C28'] for points in widths]

    # 선을 빼면 네 슬라이드의 도형이 같아야 한다
    without_line = [re.search(r'<div class="ppt-element.*', re.sub(r'<span class="ppt-edge"[^>]*></span>', '', slide), re.S)[0]
                    for slide in slides]
    assert 'border' not in without_line[0]
    assert len({re.sub(r'image\d+|box-shadow:[^;"]*', '', markup) for markup in without_line}) == 1

    stylesheet = (tmp_path / 'out' / 'lines.css').read_text(encoding='utf-8')
    assert re.search(r'\.ppt-edge \{ position: absolute;', stylesheet)
    assert re.search(r'\.ppt-text-block \{ position: relative;', stylesheet), 'the line must stay behind the text'
    assert re.search(r'\.ppt-element > img \{ position: absolute;[^}]*overflow: hidden;', stylesheet), \
        'a picture must not push the text of its shape down, nor its alt text cover other shapes'


def test_line_on_a_shape_thinner_than_itself_is_one_stroke(tmp_path):
    deck = Presentation()
    shapes = deck.slides.add_slide(deck.slide_layouts[6]).shapes
    for size in ((Inches(3), Emu(0)), (Emu(0), Inches(3))):
        shape = shapes.add_shape(1, Inches(1), Inches(1), *size)
        shape.line.color.rgb, shape.line.width = RGBColor(200, 60, 40), Pt(3)
    deck.save(tmp_path / 'thin.pptx')
    page = EnhancedPPTXToHTMLV2(tmp_path / 'thin.pptx', tmp_path / 'out').convert().read_text(encoding='utf-8')
    assert re.findall(r'class="ppt-edge" style="([^"]*)"', page) == [
        'inset: -2.00px 0 auto; border-top: 4.00px solid #C83C28',
        'inset: 0 auto 0 -2.00px; border-left: 4.00px solid #C83C28']


def test_skip_hidden_and_awkward_file_names(tmp_path):
    deck = rewrite(tmp_path / '분기 보고 #2 50%.pptx', lambda name, data: (
        data.replace(b'<p:sld ', b'<p:sld show="0" ', 1) if name == 'ppt/slides/slide2.xml' else data))
    result = subprocess.run([sys.executable, str(SCRIPT), str(deck), str(tmp_path / 'out'), '--skip-hidden', '--single-file'],
                            stdout=subprocess.PIPE, stderr=subprocess.PIPE)
    assert result.returncode == 0, result.stderr
    markup = (tmp_path / 'out' / '분기 보고 #2 50%.html').read_text(encoding='utf-8')
    assert markup.count('<section class="slide') == 5
    single = (tmp_path / 'out' / '분기 보고 #2 50%.single.html').read_text(encoding='utf-8')
    assert '<script src=' not in single and '<link rel="stylesheet"' not in single


@pytest.mark.parametrize('content, reason', [
    (b'plain text', 'not a PowerPoint .pptx deck'),
    (b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1', 'password-protected'),
])
def test_wrong_files_get_a_reason(tmp_path, content, reason):
    deck = tmp_path / 'deck.pptx'
    deck.write_bytes(content)
    with pytest.raises(InputError, match=reason):
        check_presentation(deck)
    assert reason in json.loads(convert_for_browser(str(deck), str(tmp_path / 'work')))['error']['en']


def test_browser_entry_returns_a_page_and_a_bundle(tmp_path):
    deck = tmp_path / 'sample-deck.pptx'
    shutil.copyfile(str(SAMPLE), str(deck))
    steps = []
    summary = json.loads(convert_for_browser(str(deck), str(tmp_path), False, lambda n, total: steps.append((n, total))))
    assert summary == {'slides': 6, 'charts': 3, 'tables': 1, 'media': 0, 'notes': {'en': [], 'ko': []}}
    assert steps[-1] == (6, 6)
    assert (tmp_path / 'single.html').is_file()
    with zipfile.ZipFile(tmp_path / 'bundle.zip') as bundle:
        assert 'sample-deck/sample-deck.html' in bundle.namelist()


def test_library_import_from_the_repository_root():
    code = 'from scripts.convert_pptx_to_html_v2 import EnhancedPPTXToHTMLV2'
    assert subprocess.run([sys.executable, '-c', code], cwd=str(ROOT)).returncode == 0
