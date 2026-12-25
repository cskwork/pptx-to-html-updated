import pytest

from chart_extractor import ChartExtractor, axis_titles, chart_name, chart_table
from logger import ConversionLogger
from xml_helpers import xml


def series(name, values, extra=''):
    points = ''.join(f'<c:pt idx="{i}"><c:v>{v}</c:v></c:pt>' for i, v in enumerate(values) if v is not None)
    names = ''.join(f'<c:pt idx="{i}"><c:v>Q{i + 1}</c:v></c:pt>' for i in range(len(values)))
    return (f'<c:ser><c:tx><c:strRef><c:strCache><c:pt idx="0"><c:v>{name}</c:v></c:pt></c:strCache></c:strRef></c:tx>'
            f'{extra}<c:cat><c:strRef><c:strCache><c:ptCount val="{len(values)}"/>{names}</c:strCache></c:strRef></c:cat>'
            f'<c:val><c:numRef><c:numCache><c:ptCount val="{len(values)}"/>{points}</c:numCache></c:numRef></c:val></c:ser>')


def build(plot, chart_extra='', logger=None):
    extractor = ChartExtractor(None, logger or ConversionLogger(), lambda fill: '#123456', lambda name: '#111111')
    return extractor.build_config(xml(
        f'<c:chartSpace><c:chart>{chart_extra}<c:plotArea>{plot}</c:plotArea></c:chart></c:chartSpace>'))


def bars(*all_series, direction='col', grouping='clustered', extra='', axes=''):
    return (f'<c:barChart><c:barDir val="{direction}"/><c:grouping val="{grouping}"/>{"".join(all_series)}{extra}</c:barChart>'
            f'<c:catAx/><c:valAx>{axes}</c:valAx>')


def test_chart_data_is_read_from_the_plot_area():
    config = build(bars(series('Sales', [1, 2.5]), series('Costs', [3, 4])))
    assert config['type'] == 'bar'
    assert config['data']['labels'] == ['Q1', 'Q2']
    assert [d['label'] for d in config['data']['datasets']] == ['Sales', 'Costs']
    assert config['data']['datasets'][0]['data'] == [1, 2.5]


def test_missing_point_stays_a_gap():
    assert build(bars(series('Sales', [1, None, 3])))['data']['datasets'][0]['data'] == [1, None, 3]


def test_percent_stacked_values_are_shares():
    config = build(bars(series('A', [1]), series('B', [3]), grouping='percentStacked'))
    assert [d['data'][0] for d in config['data']['datasets']] == pytest.approx([0.25, 0.75])
    assert config['options']['scales']['y']['stacked'] is True


def line(*all_series):
    return (f'<c:lineChart><c:grouping val="standard"/>{"".join(all_series)}<c:axId val="502"/></c:lineChart>'
            '<c:valAx><c:axId val="502"/></c:valAx>')


def percent_columns_with_line():
    columns = bars(series('A', [30, 20]), series('B', [70, 60]), grouping='percentStacked',
                   extra='<c:axId val="12"/>', axes='<c:axId val="12"/>')
    return build(columns + line(series('Total', [3000, 2000])))


def test_percent_stacked_chart_keeps_the_numbers_to_read():
    config = percent_columns_with_line()
    assert [d.get('values') for d in config['data']['datasets']] == [[30, 20], [70, 60], None]
    assert chart_table(config)['rows'] == [['Q1', 30, 70, 3000], ['Q2', 20, 60, 2000]]


def test_only_the_percent_stacked_group_becomes_shares():
    config = percent_columns_with_line()
    a, b, total = config['data']['datasets']
    assert (a['data'], b['data']) == ([0.3, 0.25], [0.7, 0.75])
    assert total['data'] == [3000, 2000] and total['yAxisID'] == 'y1'
    scales = config['options']['scales']
    assert scales['y']['max'] == 1
    assert 'max' not in scales['y1'] and scales['y1']['stacked'] is False


def test_lines_over_stacked_columns_are_not_piled_up():
    columns = bars(series('A', [1]), grouping='stacked')
    lines = f'<c:lineChart><c:grouping val="standard"/>{series("X", [5])}{series("Y", [6])}</c:lineChart>'
    column, x, y = build(columns + lines)['data']['datasets']
    assert 'stack' not in column and x['stack'] != y['stack']


def test_single_bar_keeps_its_own_colour():
    point = '<c:dPt><c:idx val="1"/><c:spPr><a:solidFill/></c:spPr></c:dPt>'
    assert build(bars(series('A', [1, 2, 3], point)))['data']['datasets'][0]['backgroundColor'] == [
        '#111111', '#123456', '#111111']


@pytest.mark.parametrize('code, label', [
    ('mmm', 'Mar'), ('mmm-yy', 'Mar-26'), ('m/d/yyyy', '3/5/2026'), ('[$-409]d\\-mmm;@', '5-Mar'),
    ('yyyy"년" m"월"', '2026년 3월'), ('yyyy-mm-dd h:mm', '2026-03-05'), ('[Red]0.00', '46086.00'), ('General', '46086')
])
def test_category_dates_follow_their_format(code, label):
    points = f'<c:cat><c:numRef><c:numCache><c:formatCode>{code}</c:formatCode><c:pt idx="0"><c:v>46086</c:v></c:pt></c:numCache></c:numRef></c:cat>'
    values = '<c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val>'
    assert build(bars(f'<c:ser>{points}{values}</c:ser>'))['data']['labels'] == [label]


def test_columns_take_a_colour_each_when_the_deck_varies_them():
    varied = bars(series('A', [1, 2]), extra='<c:varyColors val="1"/>')
    assert build(varied)['data']['datasets'][0]['backgroundColor'] == ['#111111', '#111111']


def test_axis_follows_the_percent_format_of_its_data():
    data = series('A', [0.1]).replace('<c:numCache>', '<c:numCache><c:formatCode>0.0%</c:formatCode>')
    linked = '<c:numFmt formatCode="General" sourceLinked="1"/>'
    fixed = '<c:numFmt formatCode="General" sourceLinked="0"/>'
    ticks = [build(bars(data, axes=axis))['options']['scales']['y']['ticks'] for axis in ('', linked, fixed)]
    assert ['numberFormat' in tick for tick in ticks] == [True, True, False]


def test_line_points_stand_between_the_ticks_unless_the_deck_says_otherwise():
    plot = line(series('A', [1, 2])) + '<c:catAx/>'
    assert build(plot)['options']['scales']['x']['offset'] is True
    on_ticks = plot.replace('</c:valAx>', '<c:crossBetween val="midCat"/></c:valAx>')
    assert build(on_ticks)['options']['scales']['x']['offset'] is False


def test_horizontal_bars_swap_the_axes():
    options = build(bars(series('A', [1]), direction='bar'))['options']
    assert options['indexAxis'] == 'y'
    assert options['scales']['x']['beginAtZero'] is True


def test_deleted_axis_is_hidden_even_without_a_val_attribute():
    assert build(bars(series('A', [1]), axes='<c:delete/>'))['options']['scales']['y']['display'] is False
    assert build(bars(series('A', [1]), axes='<c:delete val="0"/>'))['options']['scales']['y']['display'] is True


def test_single_series_supplies_the_title_unless_it_was_deleted():
    plot = bars(series('Sales', [1]))
    assert build(plot)['options']['plugins']['title']['text'] == 'Sales'
    assert build(plot, '<c:autoTitleDeleted val="1"/>')['options']['plugins']['title']['display'] is False


def test_data_labels_keep_their_kind_and_colour():
    labels = '<c:dLbls><c:txPr><a:p><a:pPr><a:defRPr><a:solidFill/></a:defRPr></a:pPr></a:p></c:txPr><c:showPercent val="1"/></c:dLbls>'
    config = build(f'<c:pieChart>{series("A", [1, 3])}{labels}</c:pieChart>')
    assert config['data']['datasets'][0]['valueLabels'] == {'parts': ['share'], 'color': '#123456'}


def test_category_names_are_part_of_the_label():
    labels = '<c:dLbls><c:showVal val="0"/><c:showCatName val="1"/><c:showPercent val="1"/></c:dLbls>'
    config = build(f'<c:pieChart>{series("A", [1, 3], labels)}</c:pieChart>')
    assert config['data']['datasets'][0]['valueLabels']['parts'] == ['category', 'share']


SHOW_VALUE = '<c:dLbls><c:showVal val="1"/></c:dLbls>'


def labelled(config):
    return [d['label'] for d in config['data']['datasets'] if 'valueLabels' in d]


def test_labels_stay_on_the_series_that_has_them():
    assert labelled(build(line(series('A', [1]), series('Total', [2], SHOW_VALUE)))) == ['Total']
    columns = bars(series('A', [1]), series('B', [2]), grouping='stacked')
    config = build(columns + line(series('Total', [3], SHOW_VALUE)))
    assert labelled(config) == ['Total']
    assert config['options']['plugins']['valueLabels']['size'] > 0


def test_labels_of_the_group_reach_every_series_without_its_own():
    off = '<c:dLbls><c:delete val="1"/></c:dLbls>'
    assert labelled(build(bars(series('A', [1]), series('B', [2], off), series('C', [3]), extra=SHOW_VALUE))) == ['A', 'C']


def test_one_bar_may_have_its_own_label():
    text = '<c:tx><c:rich><a:p><a:r><a:t>Best </a:t></a:r><a:r><a:t>month</a:t></a:r></a:p></c:rich></c:tx>'
    labels = f'<c:dLbls><c:dLbl><c:idx val="1"/>{text}<c:showVal val="1"/></c:dLbl><c:showVal val="0"/></c:dLbls>'
    spec = build(bars(series('A', [1, 2], labels)))['data']['datasets'][0]['valueLabels']
    assert spec == {'parts': [], 'points': {'1': {'parts': ['value'], 'text': 'Best month'}}}


@pytest.mark.parametrize('volume', ['', bars(series('Volume', [100, 200]))])
def test_chart_that_cannot_be_drawn_keeps_its_numbers_in_a_table(volume):
    logger = ConversionLogger()
    logger.current_slide = 5
    config = build(volume + f'<c:stockChart>{series("Open", [1, 2])}{series("Close", [2, None])}</c:stockChart>', logger=logger)
    assert config['tableOnly'] is True and chart_name(config, 'ko-KR') == '주식형 차트'
    table = chart_table(config)
    assert table['header'][-2:] == ['Open', 'Close'] and [row[-2:] for row in table['rows']] == [[1, 2], [2, None]]
    assert ('Volume' in table['header']) is bool(volume)
    note, = logger.notes('ko')
    assert note['slide'] == 5 and '주식형 차트는' in note['text'] and '.xml' not in note['text']


def test_undrawable_chart_without_numbers_is_left_out():
    assert build('<c:stockChart><c:ser/></c:stockChart>') is None


def with_format(name, values, code, extra=''):
    return series(name, values, extra).replace('<c:numCache>', f'<c:numCache><c:formatCode>{code}</c:formatCode>')


def test_table_shows_currency_and_every_decimal():
    assert chart_table(build(bars(with_format('A', [1250000, 1250000.5], '₩#,##0'))))['rows'] == [['Q1', '₩1,250,000'], ['Q2', '₩1,250,000.5']]
    assert chart_table(build(bars(with_format('A', [0.0312, 0.0398], '0%'))))['rows'] == [['Q1', '3.12%'], ['Q2', '3.98%']]


def test_number_format_that_cannot_be_kept_is_reported():
    logger = ConversionLogger()
    config = build(bars(with_format('A', [0.5, 0.25], '# ?/?')), logger=logger)
    assert 'format' not in config['data']['datasets'][0]
    assert '# ?/?' in str(logger.stats['warnings'])


def test_display_units_are_reported_and_never_mixed_with_full_numbers():
    logger = ConversionLogger()
    labels = '<c:dLbls><c:numFmt formatCode="#,##0&quot;K&quot;" sourceLinked="0"/><c:showVal/></c:dLbls>'
    config = build(bars(series('A', [1250000], labels), axes='<c:numFmt formatCode="#,##0&quot;K&quot;"/><c:dispUnits><c:builtInUnit val="thousands"/></c:dispUnits>'),
                   logger=logger)
    assert 'format' not in config['data']['datasets'][0]['valueLabels'] and 'numberFormat' not in config['options']['scales']['y']['ticks']
    assert 'larger units' in str(logger.stats['warnings'])


def test_chart_can_be_read_as_a_table():
    table = chart_table(build(bars(series('Sales', [1, None]))))
    assert table == {'header': ['', 'Sales'], 'rows': [['Q1', 1], ['Q2', None]]}


def test_table_keeps_what_a_chart_may_leave_out():
    custom = ('<c:dLbls><c:dLbl><c:idx val="1"/><c:tx><c:rich><a:p><a:r><a:t>Best month</a:t></a:r></a:p></c:rich></c:tx><c:showVal/></c:dLbl>'
              '<c:showVal/></c:dLbls>')
    assert chart_table(build(bars(series('A', [1, 2], custom)))) == {'header': ['', 'A', 'Label'], 'rows': [['Q1', 1, ''], ['Q2', 2, 'Best month']]}
    pie = chart_table(build(f'<c:pieChart>{series("S", [1, 3])}</c:pieChart>'))
    assert pie == {'header': ['', 'S', 'Share'], 'rows': [['Q1', 1, '25.0%'], ['Q2', 3, '75.0%']]}
    numbers = ''.join(f'<c:{tag}><c:numCache><c:ptCount val="1"/><c:pt idx="0"><c:v>{value}</c:v></c:pt></c:numCache></c:{tag}>'
                      for tag, value in (('xVal', 4), ('yVal', 5), ('bubbleSize', 60)))
    bubble = chart_table(build(f'<c:bubbleChart><c:ser>{numbers}</c:ser></c:bubbleChart><c:valAx/>'))
    assert bubble == {'header': ['Series', 'X', 'Y', 'Size'], 'rows': [['Series 1', 4, 5, 60]]}


def axis(tag, number, title='', extra=''):
    title = f'<c:title><c:tx>{title}</c:tx></c:title>' if title else ''
    return f'<c:{tag}><c:axId val="{number}"/>{extra}{title}</c:{tag}>'


def points(name, pairs, x_axis, y_axis):
    def numbers(tag, values):
        cells = ''.join(f'<c:pt idx="{i}"><c:v>{v}</c:v></c:pt>' for i, v in enumerate(values))
        return f'<c:{tag}><c:numCache>{cells}</c:numCache></c:{tag}>'
    xs, ys = zip(*pairs)
    return (f'<c:scatterChart><c:ser><c:tx><c:v>{name}</c:v></c:tx>{numbers("xVal", xs)}{numbers("yVal", ys)}</c:ser>'
            f'<c:axId val="{x_axis}"/><c:axId val="{y_axis}"/></c:scatterChart>')


def second_axis_chart(values, direction, grouping, kind, second='minMax', category_extra='<c:delete val="1"/>'):
    """첫 시리즈는 첫 축에, 둘째 시리즈는 두 번째 축에 놓인 차트. PowerPoint처럼 둘째 값 축을 둘째 항목 축보다 먼저 적는다."""
    first, other = (series(name, numbers, SHOW_VALUE) for name, numbers in values.items())
    group = f'<c:barDir val="{direction}"/><c:grouping val="{grouping}"/>'
    second_group = (f'<c:barChart>{group}{other}<c:axId val="3"/><c:axId val="4"/></c:barChart>' if kind == 'bar'
                    else f'<c:lineChart><c:grouping val="standard"/>{other}<c:axId val="3"/><c:axId val="4"/></c:lineChart>')
    return (f'<c:barChart>{group}{first}<c:axId val="1"/><c:axId val="2"/></c:barChart>{second_group}'
            + axis('catAx', 1, rich('Age group')) + axis('valAx', 2, rich('Thousands of men'))
            + axis('valAx', 4, rich('Women'), f'<c:scaling><c:orientation val="{second}"/></c:scaling>')
            + axis('catAx', 3, '', category_extra))


def rich(*paragraphs):
    return f'<c:rich>{"".join(f"<a:p><a:r><a:t>{text}</a:t></a:r></a:p>" for text in paragraphs)}</c:rich>'


REVENUE = 'Revenue in thousands of euros, before tax and after returns, all regions'


@pytest.mark.parametrize('direction, expected', [
    ('col', ['Horizontal axis: Region', f'Vertical axis: {REVENUE}']),
    ('bar', [f'Horizontal axis: {REVENUE}', 'Vertical axis: Region'])])
def test_axis_titles_are_listed_in_full(direction, expected):
    plot = (f'<c:barChart><c:barDir val="{direction}"/>{series("A", [4, 3])}<c:axId val="1"/><c:axId val="2"/></c:barChart>'
            + axis('catAx', 1, rich('Region')) + axis('valAx', 2, rich(REVENUE)))
    assert axis_titles(build(plot)) == expected


def test_axis_titles_name_the_series_they_belong_to():
    plot = (f'<c:barChart>{series("Sales", [4])}<c:axId val="1"/><c:axId val="2"/></c:barChart>'
            f'<c:lineChart>{series("Margin", [0.4])}<c:axId val="3"/><c:axId val="4"/></c:lineChart>'
            + axis('catAx', 1, rich('Year')) + axis('valAx', 2, rich('Millions', 'of euros')) + '<c:catAx><c:axId val="3"/></c:catAx>'
            + axis('valAx', 4, '<c:strRef><c:strCache><c:pt idx="0"><c:v>Share of sales</c:v></c:pt></c:strCache></c:strRef>'))
    config = build(plot)
    assert axis_titles(config) == ['Horizontal axis: Year', 'Left axis (Sales): Millions of euros', 'Right axis (Margin): Share of sales']
    assert chart_name(config) == 'Combined chart'


def test_second_axis_of_horizontal_bars_is_at_the_top():
    config = build(second_axis_chart({'Men': [40, 55], 'Women': [38, 52]}, 'bar', 'clustered', 'bar', 'maxMin'))
    assert axis_titles(config) == ['Bottom axis (Men): Thousands of men', 'Top axis (Women): Women', 'Vertical axis: Age group']
    assert {d['label']: d.get('xAxisID') for d in config['data']['datasets']} == {'Men': None, 'Women': 'x1'}
    assert config['options']['scales']['x1']['reverse'] is True and 'y1' not in config['options']['scales']


def test_second_horizontal_axis_of_a_scatter_chart_is_named():
    plot = (points('Shops', [(1, 4)], 1, 2) + points('Depots', [(100, 40)], 4, 3)
            + axis('valAx', 1, rich('Distance in km')) + axis('valAx', 2, rich('Sales'))
            + axis('valAx', 3, rich('Stock')) + axis('valAx', 4, rich('Floor area')))
    assert axis_titles(build(plot)) == ['Bottom axis (Shops): Distance in km', 'Top axis (Depots): Floor area',
                                        'Left axis (Shops): Sales', 'Right axis (Depots): Stock']


def test_hidden_second_x_axis_shares_the_first_one():
    plot = (points('A', [(1, 4)], 1, 2) + points('B', [(2, 40)], 4, 3) + axis('valAx', 1) + axis('valAx', 2)
            + axis('valAx', 3) + axis('valAx', 4, '', '<c:delete val="1"/>'))
    assert set(build(plot)['options']['scales']) == {'x', 'y', 'y1'}


def test_visible_second_category_axis_is_listed_with_its_names():
    plot = second_axis_chart({'Men': [40, 55], 'Women': [38, 52]}, 'col', 'clustered', 'line', category_extra='')
    head, tail = plot.split('<c:lineChart>')
    assert axis_titles(build(plot))[-1].startswith('Right axis')
    plot = f"{head}<c:lineChart>{tail.replace('Q1', 'Osaka').replace('Q2', 'Lyon')}"
    assert axis_titles(build(plot))[-1] == 'Second category axis (Women): Osaka, Lyon'


def test_table_and_axis_headings_keep_the_order_of_the_deck():
    config = build(bars(series('Revenue', [1]), series('Cost', [2]), direction='bar'))
    assert chart_table(config) == {'header': ['', 'Revenue', 'Cost'], 'rows': [['Q1', 1, 2]]}


def test_logarithmic_axis_is_reported():
    logger = ConversionLogger()
    build(bars(series('A', [1, 10000]), axes='<c:scaling><c:logBase val="10"/></c:scaling>'), logger=logger)
    assert 'logarithmic' in str(logger.stats['warnings'])


def test_table_lists_points_over_bars_by_their_x_value():
    plot = bars(series('Budget', [120, 90]), extra='<c:axId val="1"/>') + points('Target', [(1.5, 50), (2, 70), (3, 20)], 3, 4)
    table = chart_table(build(plot))
    assert table == {'header': ['', 'Budget', 'Target'],
                     'rows': [['Q1', 120, None], ['Q2', 90, None], ['X = 1.5', None, 50], ['X = 2', None, 70], ['X = 3', None, 20]]}


def test_scatter_axis_titles_explain_x_and_y():
    numbers = ''.join(f'<c:{tag}><c:numCache><c:pt idx="0"><c:v>4</c:v></c:pt></c:numCache></c:{tag}>' for tag in ('xVal', 'yVal'))
    plot = (f'<c:scatterChart><c:ser>{numbers}</c:ser><c:axId val="1"/><c:axId val="2"/></c:scatterChart>'
            + axis('valAx', 1, rich('Distance in km')) + axis('valAx', 2, rich('Weekly sales')))
    assert axis_titles(build(plot)) == ['X axis: Distance in km', 'Y axis: Weekly sales']
    # PowerPoint은 Y축을 먼저 적기도 한다. 어느 축인지는 그룹의 c:axId 순서가 정한다
    head = plot.split('<c:valAx>')[0]
    assert axis_titles(build(head + axis('valAx', 2, rich('Weekly sales')) + axis('valAx', 1, rich('Distance in km')))) == axis_titles(build(plot))


@pytest.mark.parametrize('direction, name', [('col', 'Column chart'), ('bar', 'Bar chart')])
def test_chart_without_a_title_is_named_after_its_kind(direction, name):
    assert chart_name(build(bars(series('A', [1]), series('B', [1]), direction=direction))) == name


def test_table_names_every_level_of_a_category():
    levels = [['Q1', 'Q2', 'Q1', 'Q2'], ['2024', None, '2025', None]]
    names = ''.join(f'<c:lvl>{"".join(f"""<c:pt idx="{i}"><c:v>{text}</c:v></c:pt>""" for i, text in enumerate(level) if text)}</c:lvl>' for level in levels)
    plain = series('A', [1, 2, 3, 4])
    start, end = plain.index('<c:cat>'), plain.index('</c:cat>')
    config = build(bars(f'{plain[:start]}<c:cat><c:multiLvlStrRef><c:multiLvlStrCache><c:ptCount val="4"/>{names}</c:multiLvlStrCache></c:multiLvlStrRef>{plain[end:]}'))
    assert config['data']['labels'] == levels[0]
    assert [row[0] for row in chart_table(config)['rows']] == ['2024, Q1', '2024, Q2', '2025, Q1', '2025, Q2']
