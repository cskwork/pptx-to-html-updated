"""
차트의 글자가 네 가지 규칙을 지키는지, 실제 Chart.js로 그려 확인한다 (Node.js 필요).
  1. 숫자는 제 점에 온전하게 적힌다.
  2. 그림 영역은 캔버스의 35% 이상이다 (원형과 방사형은 반지름이 짧은 변의 25% 이상). 안 되면 표를 보여 준다.
  3. 이름은 온전하거나 …으로 끝나며, 잘리거나 겹치지 않는다.
  4. 데이터 레이블의 내용은 그림의 배치를 바꾸지 않는다.
"""

import json
import math
import shutil
import subprocess
from itertools import product
from pathlib import Path

import pytest

import bundle
from chart_extractor import axis_titles, chart_table
from logger import ConversionLogger
from test_chart_extractor import SHOW_VALUE, axis, bars, build, line, points, rich, second_axis_chart, series

pytestmark = pytest.mark.skipif(shutil.which('node') is None, reason='Node.js is not installed')
RUNNER = Path(__file__).with_name('chart_label_boxes.js')
NO_TITLE = '<c:autoTitleDeleted val="1"/>'
DECK_COLOUR = '#123456'  # build()가 모든 채우기 색을 이 색으로 읽는다


def legend(place):
    return f'{NO_TITLE}<c:legend><c:legendPos val="{place}"/></c:legend>'


def show(*names):
    return f'<c:dLbls>{"".join(f"<c:show{name}/>" for name in names)}</c:dLbls>'


def resize_text(node, size):
    """축, 범례, 제목과 데이터 레이블의 글자 크기를 모두 바꾼다"""
    for key, value in node.items():
        if key == 'size':
            node[key] = round(size, 1)
        elif isinstance(value, dict):
            resize_text(value, size)


def configure(plot, chart_extra=NO_TITLE, size=(600, 340), points=None, names=None):
    config = build(plot, chart_extra)
    if points:
        resize_text(config['options'], points * 96 / 72)
    if names:
        config['data']['labels'] = list(names)
    return {'config': config, 'size': size}


def draw_all(jobs):
    run = subprocess.run(['node', str(RUNNER), str(bundle.VIEWER_DIR)], input=json.dumps(jobs), capture_output=True, text=True, encoding='utf-8')
    assert run.returncode == 0, run.stderr
    charts = json.loads(run.stdout)
    for job, chart in zip(jobs, charts):
        check_rules(job['config'], chart)
    return charts


def draw(*args, **options):
    chart, = draw_all([configure(*args, **options)])
    assert not chart['table']
    return chart


def labels_of(chart):
    return [text for text in chart['texts'] if text['kind'] == 'label']


def texts(chart):
    return [label['text'] for label in labels_of(chart)]


def drawn_names(chart):
    return [text['text'] for text in chart['texts'] if text['kind'] == 'chart']


def check_rules(config, chart):
    if chart['table']:
        return
    width, height, area = chart['width'], chart['height'], chart['area']
    if chart['radius'] is not None:
        assert chart['radius'] >= 0.25 * min(width, height) - 0.5
    else:
        assert area['right'] - area['left'] >= 0.35 * width - 0.5 and area['bottom'] - area['top'] >= 0.35 * height - 0.5, area
    assert not chart['outside'] and not chart['overlaps']

    # 이름은 원래 이름의 앞부분이고, …이 없으면 낱말 사이에서만 끝난다
    whole = [str(name) for name in config['data']['labels'] + [d['label'] for d in config['data']['datasets']]]
    words = {word for name in whole for word in name.split()}
    for text in chart['texts']:
        shown = text['text']
        if text['kind'] == 'label' or shown.replace(',', '').replace('.', '').replace('-', '').replace('%', '').replace('₩', '').isdigit():
            continue
        has_titles = [node.get('title', {}).get('display') for node in (config['options']['plugins'], *config['options'].get('scales', {}).values())]
        if any(has_titles) or any(ord(letter) > 0x2e80 for letter in shown):
            continue
        assert '…' not in shown[:-1]
        if shown.endswith('…'):
            assert any(shown[:-1] in name for name in whole), shown
        else:
            assert set(shown.split()) <= words, shown


def distance(label, mark):
    x, y = mark['tip']
    return math.hypot(max(0, abs(x - label['x']) - label['width'] / 2), max(0, abs(y - label['y']) - label['size'] * 0.35))


DEPARTMENTS = ['Customer support', 'Human resources', 'Research and development', 'Finance and accounting', 'Marketing and sales',
               'Legal and compliance', 'Information technology', 'Pharmaceuticals']
SHORT = ['North', 'South', 'East', 'West', 'Asia', 'Africa']
MONTHS = [f'2024-{month:02d}-15' for month in range(1, 13)] + [f'2025-{month:02d}-15' for month in range(1, 13)]
MIXED = ['Donaudampfschifffahrtsgesellschaft' * 2, 'B', 'Kundenbetreuung und Vertrieb',
         '남부지역운영및물류담당부서전체인력현황보고', '고객지원 및 성공 담당 부서', '연구']
NAMES = {'departments': DEPARTMENTS, 'short': SHORT, 'months': MONTHS, 'mixed': MIXED}
KINDS = ['col', 'bar', 'stacked', 'line', 'area', 'radar', 'pie', 'doughnut']
SIZES = [(422, 250), (422, 336), (288, 288), (768, 480)]
VALUES = [1234, 2345, 1890, 3120, 2760, 1470, 2980, 2210]


def plot_of(kind, count, labels, series_count):
    group = [series(f'Plan for region {n + 1}' if n else 'Actual', [VALUES[(i + n * 3) % 8] + i + n for i in range(count)], labels)
             for n in range(series_count)]
    if kind in ('col', 'bar'):
        return bars(*group, direction=kind)
    if kind == 'stacked':
        return bars(*group, grouping='stacked')
    if kind in ('line', 'area'):
        joined = ''.join(group)
        return (line(joined) if kind == 'line' else f'<c:areaChart>{joined}</c:areaChart>') + '<c:catAx/>'
    return f'<c:{kind}Chart>{"".join(group)}</c:{kind}Chart>'


@pytest.mark.parametrize('names', NAMES)
@pytest.mark.parametrize('kind', KINDS)
def test_text_and_plot_keep_the_rules_on_every_canvas(kind, names):
    labels = {'none': '', 'value': SHOW_VALUE, 'long': show('SerName', 'CatName', 'Val')}
    cases = list(product(SIZES, [12, 14, 20], [NO_TITLE, legend('r'), legend('b')], [1, 2] if kind not in ('pie', 'doughnut') else [1], labels))
    charts = draw_all([configure(plot_of(kind, len(NAMES[names]), labels[content], count), extra, size, points, NAMES[names])
                       for size, points, extra, count, content in cases])
    for (size, points, _, count, content), chart in zip(cases, charts):
        if size[1] >= 480 and points <= 14:
            assert not chart['table'], (size, points, count, content)
        if chart['table'] or content != 'value':
            continue
        for label in labels_of(chart):
            owners = [mark for mark in chart['marks'] if mark['tooltip'].endswith(f': {label["text"]}') or f': {label["text"]} (' in mark['tooltip']]
            assert owners, f'{label["text"]} is not a value of the chart'
            if kind in ('line', 'radar', 'area') or (kind == 'col' and count == 1):
                nearest = min(distance(label, mark) for mark in chart['marks'])
                assert min(distance(label, own) for own in owners) <= nearest + 3, label

    # 레이블이 짧든 길든 그림의 배치는 같다
    by_case = {}
    for (*case, content), chart in zip(cases, charts):
        by_case.setdefault(tuple(case), {})[content] = chart
    for case, found in by_case.items():
        assert found['value']['table'] == found['long']['table'], case
        assert found['value'].get('area') == found['long'].get('area') and found['value'].get('radius') == found['long'].get('radius'), case


@pytest.mark.parametrize('extra', [NO_TITLE, legend('b'), legend('r')], ids=['no legend', 'bottom', 'right'])
@pytest.mark.parametrize('size', [(768, 480), (1180, 520)])
@pytest.mark.parametrize('kind', KINDS)
def test_roomy_charts_show_every_name_and_label(kind, size, extra):
    count = 1 if kind in ('pie', 'doughnut') else 2
    chart = draw(plot_of(kind, 6, SHOW_VALUE, count), extra, size, points=12, names=SHORT)
    assert len(labels_of(chart)) == 6 * count
    if count == 2 or extra != NO_TITLE:
        assert set(SHORT) <= set(drawn_names(chart))


def on_scale(chart, scale_id, value):
    """값 하나가 그 축에서 놓여야 할 자리(px)"""
    scale, area = chart['scales'][scale_id], chart['area']
    share = (value - scale['min']) / (scale['max'] - scale['min'])
    start, end = (area['left'], area['right']) if scale_id[0] == 'x' else (area['bottom'], area['top'])
    return start + (1 - share if scale['reverse'] else share) * (end - start)


@pytest.mark.parametrize('second', ['minMax', 'maxMin'])
@pytest.mark.parametrize('kind', ['bar', 'line'])
@pytest.mark.parametrize('grouping', ['clustered', 'stacked'])
@pytest.mark.parametrize('direction', ['col', 'bar'])
def test_second_axis_keeps_every_value_on_its_category_and_scale(direction, grouping, kind, second):
    """토네이도 차트처럼 두 번째 축을 쓰는 시리즈가 남의 항목이나 남의 눈금에 그려지지 않는다"""
    values = {'Men': [40, 55, 60, 30], 'Women': [380, 520, 630, 410]}
    plot = second_axis_chart(values, direction, grouping, kind, second)
    names = ['0-19', '20-39', '40-59', '60+']
    jobs = [configure(plot, extra, size, points_, names) for size in SIZES for points_ in (12, 18) for extra in (NO_TITLE, legend('b'), legend('r'))]
    charts = [chart for chart in draw_all(jobs) if not chart['table']]
    assert len(charts) > 12
    along, across = ('x', 1) if direction == 'bar' else ('y', 0)
    for chart in charts:
        assert chart['scales'][f'{along}1']['type'] == 'linear' and [s['type'] for s in chart['scales'].values()].count('category') == 1
        assert chart['scales'][f'{along}1']['position'] == ('top' if direction == 'bar' else 'right')
        assert set(chart['legend']) <= {'Men', 'Women'} and len(chart['marks']) == 8
        start, end = (chart['area'][side] for side in (('bottom', 'top') if direction == 'bar' else ('left', 'right')))
        for mark in chart['marks']:
            name, shown = mark['tooltip'].split(': ')
            value = values[name][mark['index']]
            assert shown == str(value)
            assert mark['tip'][1 - across] == pytest.approx(on_scale(chart, along if name == 'Men' else f'{along}1', value), abs=0.6)
            slot = (mark['tip'][across] - start) / (end - start) * 4
            assert mark['index'] < slot < mark['index'] + 1
    # 막대는 서로를 가리지 않는다
    if kind == 'bar':
        rows = [mark['tip'][across] for mark in charts[0]['marks'] if mark['index'] == 0]
        assert abs(rows[0] - rows[1]) > 5


HIDDEN = '<c:delete val="1"/>'
CITIES, PEOPLE = {'Revenue': [1200, 900, 400, 650], 'Staff': [12, 45, 30, 8]}, {'Revenue': 'Million won', 'Staff': 'People'}


def two_pairs(kind, hidden=(), second_first=False, names=None, first_grouping='clustered'):
    """Revenue는 축 1과 2를, Staff는 축 3과 4를 쓴다. hidden은 덱이 지운 축의 번호다."""
    direction = 'bar' if kind == 'bars' else 'col'
    revenue, staff = (series(name, values) for name, values in CITIES.items())
    for old, new in (names or {}).items():
        staff = staff.replace(old, new)
    shape = f'<c:barDir val="{direction}"/>'
    groups = [f'<c:barChart>{shape}<c:grouping val="{first_grouping}"/>{revenue}<c:axId val="1"/><c:axId val="2"/></c:barChart>',
              f'<c:barChart>{shape}<c:grouping val="clustered"/>{staff}<c:axId val="3"/><c:axId val="4"/></c:barChart>' if kind == 'bars'
              else f'<c:lineChart><c:grouping val="standard"/>{staff}<c:axId val="3"/><c:axId val="4"/></c:lineChart>']
    axes = [('catAx', 1, 'City'), ('valAx', 2, 'Million won'), ('valAx', 4, 'People'), ('catAx', 3, 'Branch')]
    return ''.join(groups[::-1] if second_first else groups) + ''.join(
        axis(tag, number, rich(title), HIDDEN if number in hidden else '') for tag, number, title in axes)


@pytest.mark.parametrize('second_first', [False, True], ids=['deck order', 'second group first'])
@pytest.mark.parametrize('second_value', ['shown', 'deleted'])
@pytest.mark.parametrize('hidden_names', [(3,), (), (1, 3), (1,)], ids=['second names deleted', 'both shown', 'both deleted', 'first names deleted'])
@pytest.mark.parametrize('kind', ['line', 'bars'])
def test_every_point_is_read_on_a_visible_scale(kind, hidden_names, second_value, second_first):
    """주 축은 항목 축이 보이는 쌍이다. 지운 두 번째 값 축은 주 축의 눈금을 함께 쓴다. 그룹이 적힌 순서는 상관없다."""
    main, other = ('Staff', 'Revenue') if hidden_names == (1,) else ('Revenue', 'Staff')
    deleted = (2 if main == 'Staff' else 4,) if second_value == 'deleted' else ()
    plot = two_pairs(kind, (*hidden_names, *deleted), second_first)
    along, across, start, end = ('x', 1, 'bottom', 'top') if kind == 'bars' else ('y', 0, 'left', 'right')
    jobs = [configure(plot, legend('b'), size) for size in ((600, 340), (768, 480))]
    for job, chart in zip(jobs, draw_all(jobs)):
        assert not chart['table'] and len(chart['marks']) == 8
        for mark in chart['marks']:
            name, shown = mark['tooltip'].split(': ')
            value = CITIES[name][mark['index']]
            assert shown == f'{value:,}'
            scale = along if name == main or deleted else f'{along}1'
            assert chart['scales'][scale]['display'] is True
            assert mark['tip'][1 - across] == pytest.approx(on_scale(chart, scale, value), abs=0.6)
            slot = (mark['tip'][across] - chart['area'][start]) / (chart['area'][end] - chart['area'][start]) * 4
            assert mark['index'] < slot < mark['index'] + 1
        assert (f'{along}1' in chart['scales']) is (not deleted)
        assert chart['legend'] == (['Staff', 'Revenue'] if second_first else ['Revenue', 'Staff'])

        drawn = drawn_names(chart)
        assert {'Q1', 'Q2', 'Q3', 'Q4'}.issubset(drawn) is (hidden_names != (1, 3))
        assert (PEOPLE[main] in drawn, PEOPLE[other] in drawn) == (True, not deleted)
        headings = axis_titles(job['config'])
        assert any(PEOPLE[other] in line for line in headings) is (not deleted)
        assert [line for line in headings if line.startswith('Second')] == (['Second category axis (Staff): Branch'] if not hidden_names else [])


@pytest.mark.parametrize('hidden', [(3,), (3, 4)], ids=['two scales', 'one scale'])
@pytest.mark.parametrize('grouping', ['clustered', 'stacked'])
def test_columns_of_two_groups_never_cover_each_other(grouping, hidden):
    plot = two_pairs('bars', hidden, first_grouping=grouping).replace('barDir val="bar"', 'barDir val="col"')
    third = series('Cost', [800, 700, 350, 500])
    chart = draw(plot.replace('<c:axId val="1"/>', f'{third}<c:axId val="1"/>', 1))
    for quarter in range(4):
        slots = sorted({(round(mark['x'], 1), mark['width']) for mark in chart['marks'] if mark['index'] == quarter})
        assert len(slots) == (3 if grouping == 'clustered' else 2)
        assert all(right[0] - left[0] >= (left[1] + right[1]) / 2 - 0.5 for left, right in zip(slots, slots[1:]))


def test_names_come_from_the_main_axis_and_others_are_listed():
    for hidden in ((3,), ()):
        for second_first in (False, True):
            config = build(two_pairs('line', hidden, second_first, {'Q1': 'Osaka', 'Q2': 'Lyon'}))
            assert config['data']['labels'] == ['Q1', 'Q2', 'Q3', 'Q4']
            assert axis_titles(config)[-1] == f'Second category axis (Staff): {"" if hidden else "Branch: "}Osaka, Lyon, Q3, Q4'


def unclear_axes():
    line_group = f'<c:lineChart>{series("Third", [7, 8])}<c:axId val="5"/><c:axId val="6"/></c:lineChart>'
    dots = points('Dots', [(50, 0.5)], 3, 4) + axis('valAx', 3, '', HIDDEN) + axis('valAx', 4, '', HIDDEN)
    radar = ''.join(f'<c:radarChart>{series(name, [1, 2, 3])}<c:axId val="{n}"/><c:axId val="{n + 1}"/></c:radarChart>' for name, n in (('A', 1), ('B', 3)))
    return {
        'only the second scale is shown': two_pairs('line', (2, 3)),
        'three scales': two_pairs('line', (3,)) + line_group + axis('catAx', 5, '', HIDDEN) + axis('valAx', 6),
        'shares and numbers on one scale': two_pairs('line', (3, 4), first_grouping='percentStacked'),
        'columns and horizontal bars': two_pairs('bars', (3,)).replace('barDir val="bar"', 'barDir val="col"', 1),
        'points without a row': bars(series('A', [120, 90]), direction='bar') + dots,
        'radar with two scales': radar + axis('catAx', 1) + axis('valAx', 2) + axis('catAx', 3, '', HIDDEN) + axis('valAx', 4),
        'pie and columns': f'<c:pieChart>{series("Share", [1, 2])}</c:pieChart>' + bars(series('A', [120, 90])),
    }


@pytest.mark.parametrize('case', unclear_axes())
def test_unclear_axes_become_a_table_and_a_line_in_the_report(case):
    plot = unclear_axes()[case]
    logger = ConversionLogger()
    config = build(plot, legend('b'), logger)
    chart, = draw_all([{'config': config, 'size': (768, 480)}])
    assert chart['table']
    assert sum('shown as a table' in str(warning) for warning in logger.stats['warnings']) == 1
    # 표에는 모든 시리즈가 있고, 축 제목도 읽을 수 있다
    table = chart_table(config)
    assert all(d['label'] in table['header'] for d in config['data']['datasets'])
    headings = ' '.join(axis_titles(config))
    assert all(title in headings for title in ('City', 'Million won', 'People') if title in plot)


def test_scatter_series_with_its_own_pair_of_axes():
    plot = (points('Shops', [(1, 4), (2, 7), (3, 5)], 1, 2) + points('Depots', [(100, 40), (200, 70), (300, 50)], 4, 3)
            + axis('valAx', 1, rich('Distance')) + axis('valAx', 2) + axis('valAx', 3) + axis('valAx', 4, rich('Floor area')))
    chart = draw(plot, legend('b'))
    expected = [(1, 4), (2, 7), (3, 5), (100, 40), (200, 70), (300, 50)]
    for mark, (x, y), in zip(chart['marks'], expected):
        ids = ('x1', 'y1') if x >= 100 else ('x', 'y')
        assert mark['tip'] == pytest.approx([on_scale(chart, ids[0], x), on_scale(chart, ids[1], y)], abs=0.6)
    assert {'Distance', 'Floor area'} <= set(drawn_names(chart))


@pytest.mark.parametrize('direction', ['col', 'bar'])
def test_points_over_bars_use_their_own_numbers(direction):
    dots = [(1, 50), (2.5, 70)] if direction == 'col' else [(50, 0.5), (70, 2.5)]
    plot = (bars(series('Budget', [120, 90, 40]), direction=direction, extra='<c:axId val="1"/><c:axId val="2"/>').split('<c:catAx/>')[0]
            + points('Target', dots, 3, 4) + axis('catAx', 1) + axis('valAx', 2) + axis('valAx', 4) + axis('valAx', 3, '', '<c:delete val="1"/>'))
    chart = draw(plot)
    area = chart['area']
    for mark, (x, y) in zip(chart['marks'][-2:] if chart['marks'][-1]['tooltip'].startswith('Target') else chart['marks'][:2], dots):
        across = area['left'] + (x - 0.5) / 3 * (area['right'] - area['left']) if direction == 'col' else on_scale(chart, 'x', x)
        assert mark['tip'] == pytest.approx([across, on_scale(chart, 'y1', y)], abs=0.6)


def test_legend_keeps_the_order_of_the_deck():
    assert draw(second_axis_chart({'Sales': [1, 2], 'Margin': [3, 4]}, 'col', 'clustered', 'line'), legend('b'))['legend'] == ['Sales', 'Margin']


def test_reported_small_chart_keeps_its_columns():
    """18pt 글자, 긴 이름 여덟 개, 레이블이 달린 시리즈 둘, 아래 범례: 막대가 7px로 눌리던 차트"""
    chart = draw(plot_of('col', 8, SHOW_VALUE, 2), legend('b'), (422, 250), points=18, names=DEPARTMENTS)
    assert chart['area']['bottom'] - chart['area']['top'] >= 87
    assert len(drawn_names(chart)) > 6


def test_chart_without_room_for_a_plot_becomes_a_table():
    many = [series(f'Long series name number {n}', [n + 1, 2]) for n in range(24)]
    chart, = draw_all([configure(bars(*many), legend('b'), (300, 200), points=18)])
    assert chart['table']


def test_value_axis_numbers_are_never_cut():
    for direction in ('col', 'bar'):
        plot = bars(series('A', [123456789012, 98765432109], SHOW_VALUE), series('B', [1, 2]), direction=direction)
        for chart in draw_all([configure(plot, legend('r'), size, points) for size in SIZES for points in (12, 18)]):
            assert chart['table'] or any(text.count(',') == 3 for text in drawn_names(chart))


@pytest.mark.parametrize('cross', ['between', 'midCat'])
def test_line_labels_are_whole_and_clear_of_the_axis(cross):
    plot = line(series('A', [1234567, 2345678, 3456789], SHOW_VALUE)).replace('</c:valAx>', f'<c:crossBetween val="{cross}"/></c:valAx>')
    chart = draw(plot + '<c:catAx/>')
    assert sorted(texts(chart)) == ['1,234,567', '2,345,678', '3,456,789']
    assert all(label['x'] - label['width'] / 2 >= chart['area']['left'] - 0.5 for label in labels_of(chart))


def test_label_above_a_fixed_axis_maximum_has_room():
    chart = draw(bars(series('A', [100, 60], SHOW_VALUE), axes='<c:scaling><c:max val="100"/></c:scaling>'))
    top = next(label for label in labels_of(chart) if label['text'] == '100')
    assert top['y'] < chart['area']['top']


def test_small_numbers_do_not_become_zero():
    assert texts(draw(bars(series('A', [0.0042, 1234.567], SHOW_VALUE)))) == ['0.0042', '1,234.567']


@pytest.mark.parametrize('kind', ['pie', 'doughnut'])
@pytest.mark.parametrize('values', [[30, 25, 20, 10, 6, 4, 3, 2], [40, 20, 10, 5, 4, 4, 3, 3, 3, 2, 2, 2, 1, 1], [100, 0, 0]])
def test_pie_labels_point_at_their_slice(kind, values):
    chart = draw(f'<c:{kind}Chart>{series("S", values, show("CatName", "Percent"))}</c:{kind}Chart>')
    shown = [label for label in labels_of(chart) if label['text'].startswith('Q')]
    assert shown and shown[0]['text'] == 'Q1'
    for label in shown:
        arc = chart['marks'][int(label['text'][1:]) - 1]
        # 글자의 두 줄 가운데가 조각의 한가운데를 지나는 선 위에 있다
        share = next(text for text in labels_of(chart) if '%' in text['text'] and text['x'] == label['x'] and 0 < text['y'] - label['y'] < 30)
        dx, dy = label['x'] - arc['x'], (label['y'] + share['y']) / 2 - arc['y']
        middle = (arc['startAngle'] + arc['endAngle']) / 2
        turn = abs(math.remainder(math.atan2(dy, dx) - middle, 2 * math.pi))
        assert turn < 0.02
        assert share['text'] == f'{round(1000 * values[arc["index"]] / sum(values)) / 10:g}%'


def test_what_is_left_out_is_in_the_tooltip():
    custom = ('<c:dLbls><c:dLbl><c:idx val="1"/><c:tx><c:rich><a:p><a:r><a:t>Best month</a:t></a:r></a:p></c:rich></c:tx><c:showVal/></c:dLbl>'
              '<c:showVal/></c:dLbls>')
    assert [mark['tooltip'] for mark in draw(bars(series('A', [1, 2], custom)))['marks']] == ['A: 1', 'A: 2 Best month']
    assert draw(f'<c:pieChart>{series("S", [1, 3])}</c:pieChart>')['marks'][0]['tooltip'] == 'S: 1 (25%)'


def formatted(name, values, code, labels=SHOW_VALUE):
    return series(name, values, labels).replace('<c:numCache>', f'<c:numCache><c:formatCode>{code}</c:formatCode>')


def test_labels_tooltips_and_axis_keep_the_decimals_of_the_deck():
    chart = draw(line(formatted('Rate', [0.0312, 0.0345, 0.0398, 0.0421], '0.00%')) + '<c:catAx/>')
    assert texts(chart) == ['4.21%', '3.98%', '3.45%', '3.12%']
    assert [mark['tooltip'] for mark in chart['marks']] == ['Rate: 3.12%', 'Rate: 3.45%', 'Rate: 3.98%', 'Rate: 4.21%']
    assert '4.00%' in drawn_names(chart)


def test_currency_signs_stay_on_labels_tooltips_and_axis():
    chart = draw(bars(formatted('Sales', [1250000, -820000], '₩#,##0;[Red]-₩#,##0')))
    assert sorted(texts(chart)) == ['-₩820,000', '₩1,250,000']
    assert [mark['tooltip'] for mark in chart['marks']] == ['Sales: ₩1,250,000', 'Sales: -₩820,000']
    assert '₩500,000' in drawn_names(chart)


def test_tooltip_does_not_repeat_the_rounding_of_a_label():
    rounded = '<c:dLbls><c:numFmt formatCode="0%" sourceLinked="0"/><c:showVal/></c:dLbls>'
    chart = draw(bars(formatted('Rate', [0.0398], '0.00%', rounded)))
    assert texts(chart) == ['4%'] and chart['marks'][0]['tooltip'] == 'Rate: 3.98%'


def white(position=None):
    place = f'<c:dLblPos val="{position}"/>' if position else ''
    return ('<c:dLbls><c:txPr><a:p><a:pPr><a:defRPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:defRPr></a:pPr></a:p></c:txPr>'
            f'{place}<c:showVal/></c:dLbls>')


@pytest.mark.parametrize('direction', ['col', 'bar'])
@pytest.mark.parametrize('position', ['inEnd', 'ctr', 'inBase'])
def test_white_labels_stay_inside_their_bar_or_change_colour(direction, position):
    chart = draw(bars(series('A', [4300, 20, 5200], white(position)), direction=direction))
    assert len(labels_of(chart)) == 3
    for label, bar in zip(sorted(labels_of(chart), key=lambda item: item['text']), (chart['marks'][1], chart['marks'][0], chart['marks'][2])):
        if label['text'] == '20':
            assert label['color'] != DECK_COLOUR
            continue
        assert label['color'] == DECK_COLOUR
        if direction == 'bar':
            assert bar['base'] <= label['x'] - label['width'] / 2 and label['x'] + label['width'] / 2 <= bar['x']
        else:
            assert bar['y'] <= label['y'] <= bar['base'] and label['width'] <= bar['width']


def test_white_labels_wider_than_their_columns_change_colour():
    values = [1234567 + i * 100000 for i in range(8)]
    for plot in (bars(series('A', values, white('ctr'))),
                 bars(series('A', values, white()), grouping='stacked'),
                 line(series('A', values[:4], white('ctr'))) + '<c:catAx/>',
                 f'<c:areaChart>{series("A", values[:4], white())}</c:areaChart><c:catAx/>'):
        chart = draw(plot)
        assert labels_of(chart) and all(label['color'] != DECK_COLOUR for label in labels_of(chart))


def test_colour_of_a_label_the_deck_puts_outside_is_kept():
    chart = draw(bars(series('A', [4, 3], white('outEnd'))))
    assert len(labels_of(chart)) == 2 and all(label['color'] == DECK_COLOUR for label in labels_of(chart))


def test_label_position_and_box_are_read_from_the_deck():
    boxed = white('inBase').replace('<c:txPr>', '<c:spPr><a:solidFill><a:srgbClr val="203040"/></a:solidFill></c:spPr><c:txPr>')
    labels = build(bars(series('A', [4], boxed)))['data']['datasets'][0]['valueLabels']
    assert (labels['position'], labels['fill']) == ('inBase', DECK_COLOUR)
    flat = bars(series('A', [4], white())).replace('barChart>', 'bar3DChart>')
    assert build(flat)['data']['datasets'][0]['valueLabels']['position'] == 'inEnd'


def test_long_axis_titles_stay_on_the_canvas():
    long = ' '.join(DEPARTMENTS)
    for direction in ('col', 'bar'):
        jobs = [configure(plot_of(direction, 6, SHOW_VALUE, 1), legend(place), size, 14, DEPARTMENTS[:6]) for size in SIZES for place in 'trb']
        for job in jobs:
            for scale in job['config']['options']['scales'].values():
                scale['title'] = {'display': True, 'text': long, 'font': {'size': 18}, 'color': '#111111'}
        for chart in draw_all(jobs):
            shown = [text['text'].startswith('Customer') for text in chart.get('texts', []) if text['size'] in (12, 18)]
            assert chart['table'] or sum(shown) >= 2


@pytest.mark.parametrize('place', ['r', 'l', 'b', 't'])
def test_long_titles_take_two_lines_and_end_with_an_ellipsis(place):
    long = ' '.join(['Operations in the southern region', 'Customer support and success'] * 4)
    title = f'<c:title><c:tx><c:rich><a:p><a:r><a:t>{long}</a:t></a:r></a:p></c:rich></c:tx></c:title>'
    chart = draw(bars(*(series(name, [1, 2]) for name in DEPARTMENTS[:3])), title + legend(place).replace(NO_TITLE, ''))
    heading = [text['text'] for text in chart['texts'] if text['size'] > 16.5]
    assert len(heading) == 2 and heading[1].endswith('…') and long.startswith(' '.join(heading)[:-1])


def test_shortened_names_keep_joined_characters_together():
    family = '\U0001F468\u200d\U0001F469\u200d\U0001F467'
    chart = draw(plot_of('pie', 2, '', 1), legend('r'), names=[family * 30, 'B'])
    name, = [text for text in drawn_names(chart) if text.endswith('…')]
    assert name[:-1] == family * (len(name[:-1]) // len(family))
