import pytest

from convert_pptx_to_html_v2 import EnhancedPPTXToHTMLV2
from placeholders import PlaceholderContext, base_type
from xml_helpers import NS, xml


def shape(ph, properties='', style='', text=''):
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="1" name=""/><p:nvPr><p:ph {ph}/></p:nvPr></p:nvSpPr>'
            f'<p:spPr>{properties}</p:spPr>{style}{text}</p:sp>')


LINE = '<a:ln w="100"/>'
FILL = '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>'


def frame(x):
    return f'<a:xfrm><a:off x="{x}" y="0"/><a:ext cx="10" cy="10"/></a:xfrm>'


def context(layout='', master=''):
    return PlaceholderContext(xml(f'<p:sldLayout>{layout}</p:sldLayout>'), xml(f'<p:sldMaster>{master}</p:sldMaster>'))


def position(merged):
    return merged.find('a:xfrm/a:off', NS).get('x')


def test_position_comes_from_the_nearest_ancestor_that_has_one():
    master = shape('type="title"', frame(7))
    assert position(context(shape('type="title"'), master).shape_properties(xml(shape('type="title"')))) == '7'
    layout = shape('type="title"', frame(3))
    assert position(context(layout, master).shape_properties(xml(shape('type="title"')))) == '3'


def test_centred_title_follows_the_master_title():
    assert base_type('ctrTitle') == base_type('title') == 'title'
    merged = context(master=shape('type="title"', frame(7))).shape_properties(xml(shape('type="ctrTitle"')))
    assert merged is None or position(merged) == '7'


def test_shape_style_hides_the_fill_and_line_of_further_ancestors():
    layout = shape('type="title"', LINE + FILL)
    styled = xml(shape('type="title"', frame(1), '<p:style><a:fillRef idx="1"/></p:style>'))
    merged = context(layout).shape_properties(styled)
    assert merged.find('a:ln', NS) is None
    assert merged.find('a:solidFill', NS) is None


# Which source sets a text property. Weak to strong:
# deck default < master text style < layout placeholder < quick style < own list style < paragraph < run
SOURCES = {
    # source: (typeface, colour, size, bold)
    'default': ('Deck Default', '#111111', 11, False),
    'master': ('Master Font', '#222222', 12, True),
    'layout': ('Layout Font', '#333333', 13, False),
    'own': ('Own Font', '#555555', 15, True),
    'paragraph': ('Paragraph Font', '#666666', 16, False),
    'run': ('Run Font', '#777777', 17, True),
}
STYLE_COLOR = '#444444'
PROPERTIES = ('font_family', 'color', 'font_size', 'bold')


def run_properties(tag, source, extra=''):
    font, color, size, bold = SOURCES[source]
    return (f'<a:{tag} sz="{size}00" b="{int(bold)}"><a:solidFill><a:srgbClr val="{color[1:]}"/></a:solidFill>'
            f'<a:latin typeface="{font}"/>{extra}</a:{tag}>')


def quick_style(idx):
    return f'<p:style><a:fontRef idx="{idx}"><a:srgbClr val="{STYLE_COLOR[1:]}"/></a:fontRef></p:style>'


def level(source):
    return f'<a:lvl1pPr>{run_properties("defRPr", source)}</a:lvl1pPr>'


def run_format(tmp_path, ph, sources, style='', layout_style='', link=False):
    """Formatting of one run when only these sources set anything. ph is None for a shape that is no placeholder"""
    def text(source):
        return f'<p:txBody><a:bodyPr/><a:lstStyle>{level(source) if source in sources else ""}</a:lstStyle></p:txBody>'

    converter = EnhancedPPTXToHTMLV2(tmp_path / 'deck.pptx', tmp_path)
    converter.theme_fonts = {'major': 'Theme Major', 'minor': 'Theme Minor'}
    layout = shape(ph, style=layout_style, text=text('layout')) if ph is not None else ''
    styles = ''.join(f'<p:{name}>{level("master") if "master" in sources else ""}</p:{name}>'
                     for name in ('titleStyle', 'bodyStyle'))
    default = xml(f'<p:defaultTextStyle>{level("default")}</p:defaultTextStyle>') if 'default' in sources else None
    converter.placeholders = PlaceholderContext(
        xml(f'<p:sldLayout>{layout}</p:sldLayout>'), xml(f'<p:sldMaster><p:txStyles>{styles}</p:txStyles></p:sldMaster>'),
        default)
    own = level('own') if 'own' in sources else ''
    p_pr = f'<a:pPr>{run_properties("defRPr", "paragraph")}</a:pPr>' if 'paragraph' in sources else ''
    r_pr = run_properties('rPr', 'run') if 'run' in sources else '<a:rPr/>'
    if link:
        converter._resolve_link = lambda *_: 'https://example.com/'
        converter.theme_colors = {**converter.theme_colors, 'hlink': '#0000FF'}
    slide = shape(ph or '', style=style, text=(
        f'<p:txBody><a:bodyPr/><a:lstStyle>{own}</a:lstStyle><a:p>{p_pr}<a:r>{r_pr}<a:t>x</a:t></a:r></a:p></p:txBody>'))
    if ph is None:
        slide = slide.replace('<p:ph />', '').replace('<p:ph/>', '')
    return converter.extract_text_with_formatting(xml(slide))[0][0]['runs'][0]['formatting']


@pytest.mark.parametrize('ph', [None, 'type="title"', 'type="ctrTitle"', 'type="body" idx="1"', 'idx="1"'])
@pytest.mark.parametrize('idx', [None, 'minor', 'major', 'none'])
@pytest.mark.parametrize('strongest', range(-1, len(SOURCES)))
def test_every_text_property_follows_one_order(tmp_path, ph, idx, strongest):
    names = list(SOURCES)[:strongest + 1]
    used = [name for name in names if ph is not None or name not in ('master', 'layout')]
    result = run_format(tmp_path, ph, names, quick_style(idx) if idx else '')
    is_title = ph is not None and 'itle' in ph

    theme = 'Theme Major' if is_title else 'Theme Minor'
    expected = dict(zip(PROPERTIES, SOURCES[used[-1]] if used else (theme, None, 18, False)))
    # a quick style sets the colour, and the typeface unless its idx is none. A title keeps the heading font
    if idx and not {'own', 'paragraph', 'run'} & set(used):
        expected['color'] = STYLE_COLOR
        if idx != 'none':
            expected['font_family'] = 'Theme Major' if is_title or idx == 'major' else 'Theme Minor'
    assert {key: result[key] for key in PROPERTIES if expected[key] is not None} == \
        {key: value for key, value in expected.items() if value is not None}


def test_quick_style_of_the_layout_placeholder_is_inherited(tmp_path):
    ph = 'type="body" idx="1"'
    inherited = run_format(tmp_path, ph, ['default', 'master'], layout_style=quick_style('major'))
    assert (inherited['font_family'], inherited['color']) == ('Theme Major', STYLE_COLOR)
    listed = run_format(tmp_path, ph, ['default', 'master', 'layout'], layout_style=quick_style('major'))
    assert (listed['font_family'], listed['color']) == ('Layout Font', '#333333')


def test_link_takes_the_link_colour_of_the_theme(tmp_path):
    ph = 'type="body" idx="1"'
    assert run_format(tmp_path, ph, ['default', 'master', 'layout'], link=True)['color'] == '#0000FF'
    assert run_format(tmp_path, ph, ['master'], quick_style('minor'), link=True)['color'] == STYLE_COLOR
    assert run_format(tmp_path, ph, ['master', 'run'], quick_style('minor'), link=True)['color'] == '#777777'


@pytest.mark.parametrize('text, width, breaks', [
    ('Standards', 109, False), ('Content Elaborations', 130, False), ('STANDARDS', 130, False),
    ('https://example.com/a/very/long/address', 109, True), ('발표자료를만드는방법에대한설명', 109, False),
])
def test_only_words_far_wider_than_the_box_are_broken(tmp_path, text, width, breaks):
    converter = EnhancedPPTXToHTMLV2(tmp_path / 'deck.pptx', tmp_path)
    block = converter._build_text_block({
        'position': {'width': width}, 'paragraphs': [{'runs': [{'text': text, 'formatting': {'font_size': 18}}]}]})
    assert ('overflow-wrap: break-word' in block) == breaks


def test_table_style_sits_between_the_deck_default_and_the_cell(tmp_path):
    converter = EnhancedPPTXToHTMLV2(tmp_path / 'deck.pptx', tmp_path)
    converter.theme_fonts = {'major': 'Theme Major', 'minor': 'Theme Minor'}
    converter.placeholders = PlaceholderContext(
        default_text_style=xml(f'<p:defaultTextStyle>{level("default")}</p:defaultTextStyle>'))
    own = run_properties('rPr', 'layout')  # not bold, unlike the header row
    table = converter.extract_table(xml(
        '<p:graphicFrame><a:tbl><a:tblPr firstRow="1"><a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}'
        '</a:tableStyleId></a:tblPr><a:tblGrid><a:gridCol w="9"/><a:gridCol w="9"/></a:tblGrid><a:tr h="9">'
        '<a:tc><a:txBody><a:p><a:r><a:rPr/><a:t>x</a:t></a:r></a:p></a:txBody></a:tc>'
        f'<a:tc><a:txBody><a:p><a:r>{own}<a:t>x</a:t></a:r></a:p></a:txBody></a:tc></a:tr></a:tbl></p:graphicFrame>'),
        None, None)
    plain, formatted = (cell['text'][0]['runs'][0]['formatting'] for cell in table['rows'][0]['cells'])
    assert [plain[key] for key in PROPERTIES] == ['Theme Minor', converter.theme_colors['lt1'], 11, True]
    assert [formatted[key] for key in PROPERTIES] == list(SOURCES['layout'])
