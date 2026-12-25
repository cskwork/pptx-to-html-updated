#!/usr/bin/env python3
"""
Chart Extraction and Chart.js Integration
생성일: 2025-01-21
설명: PowerPoint 차트 XML을 Chart.js 설정으로 변환 (콤보, 누적, 가로 막대, 산점도 포함)
"""

import re
from calendar import day_abbr, day_name, month_abbr, month_name
from datetime import date, timedelta
from typing import Callable, Dict, List, Optional
from xml.etree import ElementTree as ET
import zipfile

from messages import translate
from number_format import PERCENT, UnsupportedFormat, parse_number_format, show_number
from package_paths import resolve_target

ACCENTS = ('accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6')
ROUND_CHARTS = {'pie', 'doughnut'}
POINT_CHARTS = {'scatter', 'bubble'}
MAX_BUBBLE_RADIUS = 28.0
STACKED = {'stacked', 'percentStacked'}
# 데이터 레이블에 넣을 수 있는 내용. PowerPoint가 잇는 순서대로 적는다
LABEL_PARTS = (('c:showSerName', 'series'), ('c:showCatName', 'category'), ('c:showVal', 'value'),
               ('c:showPercent', 'share'), ('c:showBubbleSize', 'size'))
# 숫자 서식에서 기호가 아닌 부분: "글자", \\글자, [색이나 로캘], 두 번째 구역부터 끝까지
_FORMAT_LITERAL = re.compile(r'"(?P<quoted>[^"]*)"|\\(?P<escaped>.)|\[[^\]]*\]|;.*')


class ChartExtractor:
    """PowerPoint 차트를 Chart.js 형식으로 변환하는 클래스"""

    NS = {
        'c': 'http://schemas.openxmlformats.org/drawingml/2006/chart',
        'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
        'rel': 'http://schemas.openxmlformats.org/package/2006/relationships'
    }
    REL_ID = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'

    # 차트 타입 매핑 (PowerPoint → Chart.js)
    CHART_TYPES = {
        'barChart': 'bar',
        'bar3DChart': 'bar',
        'lineChart': 'line',
        'line3DChart': 'line',
        'pieChart': 'pie',
        'pie3DChart': 'pie',
        'doughnutChart': 'doughnut',
        'areaChart': 'line',  # Chart.js는 fill이 있는 line으로 영역을 그린다
        'area3DChart': 'line',
        'scatterChart': 'scatter',
        'radarChart': 'radar',
        'bubbleChart': 'bubble'
    }
    # 그리지는 못하지만 숫자를 표로 보여 주는 차트
    TABLE_CHARTS = {'stockChart': 'stock', 'surfaceChart': 'surface', 'surface3DChart': 'surface', 'ofPieChart': 'pie-of-pie'}

    def __init__(self, zip_ref: zipfile.ZipFile, logger, resolve_color: Callable[[ET.Element], Optional[str]],
                 theme_color: Callable[[str], str]):
        """
        Args:
            zip_ref: PPTX 파일의 ZipFile 객체
            logger: ConversionLogger 인스턴스
            resolve_color: 채우기 엘리먼트 → hex (현재 슬라이드의 테마 기준)
            theme_color: 테마 색 이름 → hex
        """
        self.zip_ref = zip_ref
        self.logger = logger
        self.resolve_color = resolve_color
        self.theme_color = theme_color

    # === 진입점 ===

    def extract_chart_from_graphic_frame(self, graphic_frame: ET.Element, slide_rels_path: str) -> Optional[Dict]:
        """그래픽 프레임의 차트를 Chart.js 설정으로 변환. 차트가 아니면 None."""
        chart_ref = graphic_frame.find('.//c:chart', self.NS)
        if chart_ref is None:
            return None

        try:
            chart_path = self._resolve_chart_path(slide_rels_path, chart_ref.get(self.REL_ID))
            if not chart_path:
                self.logger.warning('A chart was left out because its data could not be found. '
                                    'Open the deck in PowerPoint, save it again and convert it once more.')
                return None
            config = self.build_config(ET.fromstring(self.zip_ref.read(chart_path)))
        except Exception as exc:
            self.logger.error('A chart was left out because it could not be read. '
                              'Paste it into the slide as a picture to keep it.', exception=exc)
            return None

        if config is None:
            self.logger.warning('A chart was left out because it has no data that can be read. '
                                'Paste it into the slide as a picture to keep it.')
            return None
        self.logger.increment_chart()
        return config

    def _resolve_chart_path(self, rels_path: str, rel_id: Optional[str]) -> Optional[str]:
        for rel in ET.fromstring(self.zip_ref.read(rels_path)).findall('rel:Relationship', self.NS):
            if rel.get('Id') == rel_id:
                return resolve_target(rels_path, rel.get('Target', ''))
        return None

    # === 차트 XML → 설정 ===

    def build_config(self, chart_space: ET.Element) -> Optional[Dict]:
        """c:chartSpace 엘리먼트를 Chart.js 설정으로 변환"""
        plot_area = chart_space.find('c:chart/c:plotArea', self.NS)
        if plot_area is None:
            return None

        groups = [group for group in plot_area if group.find('c:ser', self.NS) is not None]
        undrawable = next((self._local(group) for group in groups if self._local(group) not in self.CHART_TYPES), None)
        if undrawable:
            return self._table_config(chart_space, plot_area, groups, self.TABLE_CHARTS.get(undrawable, 'unknown'))
        if not groups:
            return None
        main = self._main_group(plot_area, groups)
        main_type = self.CHART_TYPES[self._local(main)]
        placed = [self._own_axes(plot_area, group, main, groups) for group in groups]
        # 항목 이름은 주 축을 쓰는 시리즈의 것이다
        main_axis = self._axes(plot_area, main)[0]
        by_main = sorted(groups, key=lambda group: self._axes(plot_area, group)[0] is not main_axis)
        named = next((s for group in by_main for s in group.findall('c:ser', self.NS) if self._categories(s)), None)
        labels = self._categories(named) if named is not None else []
        outer_labels = self._outer_categories(named) if named is not None else []

        datasets: List[Dict] = []
        notes: List[List] = []  # 표 위에 적을 [이름, 값, 내용]
        any_stacked = any(self._is_stacked(group) for group in groups)
        for number, (group, own_axes) in enumerate(zip(groups, placed)):
            chart_type = self.CHART_TYPES[self._local(group)]
            notes.extend(self._second_category_note(plot_area, group, main, labels))
            group_datasets: List[Dict] = []
            for series in group.findall('c:ser', self.NS):
                dataset = self._dataset(series, group, chart_type, len(datasets) + len(group_datasets))
                dataset.update({f'{key[0]}AxisID': key for key in own_axes})
                if any_stacked and not self._is_stacked(group):
                    # 같은 축에 누적 막대가 있어도 이 시리즈는 그 위에 쌓이지 않는다
                    dataset['stack'] = f'own{len(datasets) + len(group_datasets)}'
                elif any_stacked and group is not main:
                    # 두 그룹의 막대가 서로를 가리거나 이어 쌓이지 않게 나란히 놓는다
                    dataset['stack'] = f'group{number}'
                value_labels = self._value_labels(series, group)
                if value_labels:
                    if self._child(self._axes(plot_area, group)[1], 'c:dispUnits') is not None:
                        # 줄인 숫자에 맞춘 형식(예: #,##0"만")을 줄이지 않은 숫자에 붙이면 값이 달라진다
                        value_labels.pop('format', None)
                    dataset['valueLabels'] = value_labels
                group_datasets.append(dataset)
            if self._value(group, 'c:grouping') == 'percentStacked':
                self._to_percentages(group_datasets)
            datasets.extend(group_datasets)

        datasets = [d for d in datasets if any(v is not None for v in d['data'])]
        if not datasets:
            return None

        # 막대 그룹이 둘이면 폭을 맞춘다. 폭이 다르면 나란히 놓은 막대가 서로를 덮는다
        columns = [d for d in datasets if 'categoryPercentage' in d]
        for d in columns:
            d['categoryPercentage'] = max(column['categoryPercentage'] for column in columns)

        if main_type not in POINT_CHARTS:
            longest = max((len(d['data']) for d in datasets if d['type'] not in POINT_CHARTS), default=0)
            labels = labels + [str(i + 1) for i in range(len(labels), longest)]

        data = {'labels': labels, 'datasets': datasets}
        if outer_labels:
            data['outerLabels'] = outer_labels
        horizontal = any(map(self._is_horizontal, groups))
        options = self._options(chart_space, main, main_type, datasets, horizontal and not any_stacked)
        if horizontal:
            options['indexAxis'] = 'y'
        config = {'type': main_type, 'data': data, 'options': options}
        if self._has_unclear_axes(plot_area, groups, main, placed):
            self.logger.warning('A chart combines its axes in a way that cannot be drawn reliably, so it is shown as a table')
            config['tableOnly'] = True
            notes = self._all_axis_titles(plot_area, groups) + notes
        elif main_type == 'radar':
            self._format_ticks(options['scales']['r'], self._axes(plot_area, main)[1], main, False)
        elif main_type not in ROUND_CHARTS:
            options['scales'] = self._scales(plot_area, groups, main, placed, horizontal, datasets, len(labels),
                                             options['plugins']['legend']['labels'])
            if plot_area.find('*/c:scaling/c:logBase', self.NS) is not None:
                self.logger.warning('A chart has a logarithmic axis. It is drawn with even steps, so small values may be hard to see')
        if notes:
            data['notes'] = notes
        return config

    def _table_config(self, chart_space: ET.Element, plot_area: ET.Element, groups: List[ET.Element], kind: str) -> Optional[Dict]:
        """그릴 수 없는 종류가 든 차트. 숫자를 잃지 않게 모든 시리즈를 표로 보여 준다."""
        datasets: List[Dict] = []
        labels: List[str] = []
        for group in groups:
            for series in group.findall('c:ser', self.NS):
                source = series.find('c:val', self.NS)
                numbers = self._numbers(source if source is not None else series.find('c:yVal', self.NS))
                if any(number is not None for number in numbers):
                    datasets.append({'type': 'line', 'label': self._series_name(series, len(datasets)), 'data': numbers,
                                     **self._source_formats(series)})
                    labels = labels or self._categories(series)
        if not datasets:
            return None
        self.logger.warning('A {kind} chart cannot be drawn, so its numbers are shown as a table. '
                            'To keep its look, paste the chart as a picture in PowerPoint.', kind=kind)
        labels += [str(i + 1) for i in range(len(labels), max(len(d['data']) for d in datasets))]
        data = {'labels': labels, 'datasets': datasets, 'kind': kind, 'notes': self._all_axis_titles(plot_area, groups)}
        return {'type': 'line', 'data': data, 'options': self._options(chart_space, groups[0], 'line', datasets, False), 'tableOnly': True}

    # === 숫자의 표시 형식 ===

    def _format(self, code: Optional[str]) -> Optional[List[Dict]]:
        """표시 형식을 읽는다. 옮길 수 없으면 알리고 형식 없이 쓴다."""
        try:
            return parse_number_format(code)
        except UnsupportedFormat:
            self.logger.warning('A chart uses the number format {code}, which cannot be reproduced. '
                                'Its numbers are shown without that format.', code=code)
            return None

    def _source_formats(self, series: ET.Element) -> Dict:
        """원본 셀의 표시 형식. 점마다 다르면 pointFormats에 따로 적는다."""
        found: Dict = {}
        for tag, key in (('c:val', 'format'), ('c:yVal', 'format'), ('c:xVal', 'xFormat'), ('c:bubbleSize', 'sizeFormat')):
            source = series.find(tag, self.NS)
            if source is None:
                continue
            sections = self._format(source.findtext('.//c:formatCode', None, self.NS))
            if sections:
                found[key] = sections
            points = {pt.get('idx'): self._format(pt.get('formatCode')) or [] for pt in source.iter(f"{{{self.NS['c']}}}pt")
                      if key == 'format' and pt.get('formatCode')}
            if points:
                found['pointFormats'] = points
        return found

    def _format_ticks(self, scale: Dict, axis: Optional[ET.Element], group: ET.Element, percent: bool, tag: str = 'c:val') -> None:
        """축 눈금의 표시 형식. 원본을 따르는 축은 첫 시리즈의 셀 형식을 쓴다."""
        number_format = self._child(axis, 'c:numFmt')
        code = number_format.get('formatCode') if number_format is not None else None
        if number_format is None or self._linked(number_format):
            code = group.findtext(f'c:ser/{tag}//c:formatCode', None, self.NS) or code
        sections = self._format(code)
        if self._child(axis, 'c:dispUnits') is not None:
            self.logger.warning('A chart axis shows its numbers in larger units (such as thousands) in PowerPoint. '
                                'Here the numbers are written out in full.')
            sections = None
        if percent and '%' not in (code or ''):
            sections = PERCENT
        if sections:
            scale['ticks']['numberFormat'] = sections

    def _dataset(self, series: ET.Element, group: ET.Element, chart_type: str, position: int) -> Dict:
        """시리즈 하나를 Chart.js 데이터셋으로 변환"""
        color = self._series_color(series, chart_type) or self._accent(self._series_index(series, position))
        dataset: Dict = {'type': chart_type, 'label': self._series_name(series, position), **self._source_formats(series)}
        if chart_type == 'line' or chart_type == 'scatter':
            dataset['order'] = -1  # 콤보 차트에서 선은 막대 위에 그린다

        if chart_type in POINT_CHARTS:
            dataset['data'] = self._points(series, chart_type)
        else:
            dataset['data'] = self._numbers(series.find('c:val', self.NS))

        if chart_type in ROUND_CHARTS:
            slices = [self._accent(i) for i in range(len(dataset['data']))]
            dataset['backgroundColor'] = self._point_colors(series, slices)
            dataset['borderColor'] = '#FFFFFF'
            dataset['borderWidth'] = 1
            return dataset

        is_area = self._local(group) in ('areaChart', 'area3DChart')
        filled = is_area or self._value(group, 'c:radarStyle') == 'filled'
        dataset['borderColor'] = color
        dataset['backgroundColor'] = self._with_alpha(color, 0.55) if filled or chart_type == 'bubble' else color

        if chart_type == 'bar':
            varied = (self._flag(group, 'c:varyColors') and len(group.findall('c:ser', self.NS)) == 1
                      and self._series_color(series, chart_type) is None)
            if varied or series.find('c:dPt', self.NS) is not None:
                defaults = [self._accent(i) if varied else color for i in range(len(dataset['data']))]
                dataset['backgroundColor'] = self._point_colors(series, defaults)
            dataset['categoryPercentage'] = 1 / (1 + self._number_value(group, 'c:gapWidth', 150) / 100 / max(
                1, len(group.findall('c:ser', self.NS)) if self._value(group, 'c:grouping') == 'clustered' else 1))
            dataset['barPercentage'] = 1
        elif chart_type != 'bubble':
            dataset['fill'] = filled
            dataset['borderWidth'] = self._line_width(series)
            dataset['pointRadius'] = 0 if is_area or self._hides_markers(series, group) else 4
            if self._flag(series, 'c:smooth'):
                dataset['tension'] = 0.35
        if chart_type == 'scatter':
            dataset['showLine'] = (
                self._value(group, 'c:scatterStyle') != 'marker'
                and series.find('c:spPr/a:ln/a:noFill', self.NS) is None
            )
        return dataset

    # === 데이터 ===

    def _categories(self, series: ET.Element) -> List[str]:
        """X축 레이블. 여러 단계면 가장 안쪽 단계를 쓴다."""
        cat = series.find('c:cat', self.NS)
        if cat is None:
            return []
        first_level = cat.find('.//c:lvl', self.NS)
        texts = self._indexed_values(cat, first_level)
        code = cat.findtext('.//c:formatCode', '', self.NS)
        # 따옴표 속 글자와 색 이름([Red])을 뺀 서식에 날짜 기호가 있으면 일련번호다
        symbols = _FORMAT_LITERAL.sub('', code).lower()
        if re.search(r'[dy]|mmm', symbols):
            code = 'yyyy-mm-dd' if re.search(r'[hs]', symbols) else code
            texts = [self._date_label(t, code) if t else t for t in texts]
        elif code:
            sections = self._format(code)
            texts = [self._formatted(t, sections) if t and sections else t for t in texts]
        return [t or '' for t in texts]

    @staticmethod
    def _formatted(raw: str, sections: List[Dict]) -> str:
        try:
            return show_number(float(raw), sections, exact=False)
        except ValueError:
            return raw

    def _outer_categories(self, series: ET.Element) -> List[str]:
        """여러 단계 항목의 바깥 단계(예: 분기 위의 연도). 그림에는 없고 표에만 쓴다."""
        cat = series.find('c:cat', self.NS)
        levels = cat.findall('.//c:lvl', self.NS)[1:] if cat is not None else []
        columns = []
        for level in reversed(levels):
            # 묶음의 첫 칸에만 이름이 있다
            name, column = '', []
            for text in self._indexed_values(cat, level):
                name = text or name
                column.append(name)
            columns.append(column)
        return [', '.join(filter(None, names)) for names in zip(*columns)]

    def _indexed_values(self, source: Optional[ET.Element], level: Optional[ET.Element] = None) -> List[Optional[str]]:
        """c:pt의 idx를 지켜 값을 나열한다. 비어 있는 칸은 None으로 남긴다."""
        if source is None:
            return []
        points = {}
        for pt in (level if level is not None else source).iter(f"{{{self.NS['c']}}}pt"):
            points[int(pt.get('idx', len(points)))] = pt.findtext('c:v', None, self.NS)
        count = source.find('.//c:ptCount', self.NS)
        size = max([int(count.get('val', 0)) if count is not None else 0] + [i + 1 for i in points])
        return [points.get(i) for i in range(size)]

    def _numbers(self, source: Optional[ET.Element]) -> List[Optional[float]]:
        numbers = []
        for raw in self._indexed_values(source):
            try:
                numbers.append(float(raw))
            except (TypeError, ValueError):
                numbers.append(None)
        return numbers

    def _points(self, series: ET.Element, chart_type: str) -> List[Dict]:
        """산점도/거품형의 좌표 목록"""
        ys = self._numbers(series.find('c:yVal', self.NS))
        xs = self._numbers(series.find('c:xVal', self.NS))
        if not any(x is not None for x in xs):
            xs = [float(i + 1) for i in range(len(ys))]
        # index: 빈 점을 빼도 레이블이 제 점을 찾도록 덱의 순서를 남긴다
        points = [{'x': x, 'y': y, 'index': i} for i, (x, y) in enumerate(zip(xs, ys))]
        if chart_type == 'bubble':
            sizes = [abs(s or 0) for s in self._numbers(series.find('c:bubbleSize', self.NS))]
            largest = max(sizes, default=0) or 1
            for point, size in zip(points, sizes):
                point['size'] = size
                # 거품의 넓이가 값에 비례하도록 반지름은 제곱근을 쓴다
                point['r'] = round((size / largest) ** 0.5 * MAX_BUBBLE_RADIUS, 2)
        return [p for p in points if p['x'] is not None and p['y'] is not None]

    @staticmethod
    def _to_percentages(datasets: List[Dict]) -> None:
        """
        Chart.js에는 100% 누적이 없으므로 그릴 높이(data)만 비율로 바꾼다.
        원래 값은 values에 남겨 레이블, 툴팁, 표가 쓴다.
        """
        for d in datasets:
            d['values'] = list(d['data'])
        length = max((len(d['data']) for d in datasets), default=0)
        for i in range(length):
            total = sum(abs(d['data'][i] or 0) for d in datasets if i < len(d['data']))
            for d in datasets:
                if i < len(d['data']) and d['data'][i] is not None:
                    d['data'][i] = round(d['data'][i] / total, 4) if total else 0

    @staticmethod
    def _date_label(raw: str, code: str) -> str:
        """엑셀 날짜 일련번호를 셀 서식대로 표시"""
        try:
            day = date(1899, 12, 30) + timedelta(days=int(float(raw)))
        except (ValueError, OverflowError):
            return raw
        parts = {'yyyy': f'{day.year}', 'yy': f'{day.year % 100:02d}', 'mmmm': month_name[day.month],
                 'mmm': month_abbr[day.month], 'mm': f'{day.month:02d}', 'm': f'{day.month}',
                 'dddd': day_name[day.weekday()], 'ddd': day_abbr[day.weekday()], 'dd': f'{day.day:02d}', 'd': f'{day.day}'}
        literal, pieces = _FORMAT_LITERAL.pattern, r'yyyy|yy|m{1,4}|d{1,4}'
        return re.sub(f'{literal}|{pieces}', lambda found: parts.get(
            found.group().lower(), found.group('quoted') or found.group('escaped') or ''), code, flags=re.IGNORECASE)

    def _series_name(self, series: ET.Element, position: int) -> str:
        tx = series.find('c:tx', self.NS)
        text = tx.findtext('.//c:v', None, self.NS) if tx is not None else None
        return text or f'Series {position + 1}'

    # === 색과 선 ===

    def _accent(self, index: int) -> str:
        return self.theme_color(ACCENTS[index % len(ACCENTS)])

    def _series_index(self, series: ET.Element, position: int) -> int:
        return int(self._number_value(series, 'c:idx', position))

    def _series_color(self, series: ET.Element, chart_type: str) -> Optional[str]:
        """선 차트는 선 색, 나머지는 채우기 색"""
        fill = series.find('c:spPr/a:solidFill', self.NS)
        line = series.find('c:spPr/a:ln/a:solidFill', self.NS)
        marker = series.find('c:marker/c:spPr/a:solidFill', self.NS)
        order = (line, marker, fill) if chart_type in ('line', 'scatter', 'radar') else (fill, line)
        source = next((f for f in order if f is not None), None)
        return self.resolve_color(source) if source is not None else None

    def _point_colors(self, series: ET.Element, defaults: List[str]) -> List[str]:
        """조각이나 막대 하나에 따로 지정한 색을 기본 색 위에 덮는다"""
        colors = list(defaults)
        for point in series.findall('c:dPt', self.NS):
            fill = point.find('c:spPr/a:solidFill', self.NS)
            index = int(self._number_value(point, 'c:idx', -1))
            resolved = self.resolve_color(fill) if fill is not None else None
            if resolved and 0 <= index < len(colors):
                colors[index] = resolved
        return colors

    def _line_width(self, series: ET.Element) -> float:
        line = series.find('c:spPr/a:ln', self.NS)
        try:
            return round(max(1.0, int(line.get('w')) / 9525), 2)
        except (AttributeError, TypeError, ValueError):
            return 3

    def _hides_markers(self, series: ET.Element, group: ET.Element) -> bool:
        symbol = series.find('c:marker/c:symbol', self.NS)
        if symbol is not None:
            return symbol.get('val') == 'none'
        return self._value(group, 'c:radarStyle') == 'standard'

    @staticmethod
    def _with_alpha(color: str, alpha: float) -> str:
        return f'{color[:7]}{round(alpha * 255):02X}'

    # === 옵션 ===

    def _options(self, chart_space: ET.Element, group: ET.Element, chart_type: str, datasets: List[Dict],
                 bottom_first: bool) -> Dict:
        chart = chart_space.find('c:chart', self.NS)
        text = chart_space.find('c:txPr//a:defRPr', self.NS)
        font_px = int(text.get('sz', 1200)) / 100 * 96 / 72 if text is not None else 16
        fill = text.find('a:solidFill', self.NS) if text is not None else None
        text_color = (self.resolve_color(fill) if fill is not None else None) or self.theme_color('tx1')
        font = {'size': round(font_px, 1)}

        title = self._title(chart, datasets)
        legend = chart.find('c:legend', self.NS)
        positions = {'l': 'left', 'r': 'right', 't': 'top', 'b': 'bottom', 'tr': 'right'}
        options: Dict = {
            'responsive': False,  # 크기는 덱이 정한다. viewer.js가 슬라이드의 px로 넘긴다
            'color': text_color,
            'plugins': {
                'legend': {
                    'display': legend is not None,
                    'position': positions.get(self._value(legend, 'c:legendPos') or 'r', 'right'),
                    'labels': {'font': font, 'color': text_color, 'boxWidth': 14}
                },
                'title': {
                    'display': bool(title), 'text': title, 'color': text_color,
                    'font': {'size': round(font_px * 1.2, 1), 'weight': 'bold'}
                }
            }
        }
        if any('valueLabels' in d for d in datasets):
            options['plugins']['valueLabels'] = {'size': font['size'], 'color': text_color}
        if chart_type == 'doughnut':
            options['cutout'] = f"{self._number_value(group, 'c:holeSize', 50):.0f}%"
        if chart_type == 'radar':
            grid = {'color': self._with_alpha(text_color, 0.25)}
            options['scales'] = {'r': {'beginAtZero': True, 'grid': grid, 'angleLines': grid,
                                       'ticks': {'maxTicksLimit': 6, 'backdropColor': 'transparent'},
                                       'pointLabels': {'font': font, 'color': text_color}}}
        if bottom_first:
            # PowerPoint의 가로 막대는 묶음 안에서도 첫 시리즈를 맨 아래에 둔다
            datasets.reverse()
            options['plugins']['legend']['reverse'] = True
        return options

    def _value_labels(self, series: ET.Element, group: ET.Element) -> Optional[Dict]:
        """
        시리즈 하나의 데이터 레이블. chart_labels.js의 valueLabels 플러그인이 그린다.
        시리즈에 설정이 있으면 그것을, 없으면 차트 그룹의 설정을 따른다.
        """
        labels = series.find('c:dLbls', self.NS)
        if labels is None:
            labels = group.find('c:dLbls', self.NS)
        if labels is None:
            return None
        result = self._label_content(labels)
        points = {str(int(self._number_value(point, 'c:idx', -1))): self._label_content(point)
                  for point in labels.findall('c:dLbl', self.NS)}
        if points:
            result['points'] = points
        if self._local(group) == 'bar3DChart' and self._value(group, 'c:grouping') == 'clustered' and 'color' in result:
            # 3D 막대의 레이블은 위치를 저장하지 않으며, PowerPoint는 막대 끝에 걸쳐 놓는다
            result.setdefault('position', 'inEnd')
        return result if result['parts'] or any(p.get('text') or p['parts'] for p in points.values()) else None

    def _label_content(self, labels: ET.Element) -> Dict:
        """레이블 묶음(c:dLbls)이나 점 하나의 레이블(c:dLbl)에 보일 내용"""
        if self._flag(labels, 'c:delete'):
            return {'parts': []}
        result: Dict = {'parts': [part for flag, part in LABEL_PARTS if self._flag(labels, flag)]}
        number_format = labels.find('c:numFmt', self.NS)
        if number_format is not None and not self._linked(number_format):
            code = number_format.get('formatCode')
            # 값과 비율을 함께 쓰는 레이블에서 %는 비율의 형식이다
            result['shareFormat' if 'share' in result['parts'] and '%' in (code or '') else 'format'] = self._format(code) or []
        separator = labels.findtext('c:separator', None, self.NS)
        if separator:
            result['separator'] = separator
        fill = labels.find('c:txPr//a:defRPr/a:solidFill', self.NS)
        color = self.resolve_color(fill) if fill is not None else None
        if color:
            result['color'] = color
        box = labels.find('c:spPr/a:solidFill', self.NS)
        box_color = self.resolve_color(box) if box is not None else None
        if box_color:
            result['fill'] = box_color
        position = self._value(labels, 'c:dLblPos')
        if position:
            result['position'] = position
        rich = labels.find('c:tx/c:rich', self.NS)
        if rich is not None:
            if rich.find('.//a:fld', self.NS) is not None:
                self.logger.warning('A chart label takes its text from other cells or fields, so part of it may be missing')
            else:
                lines = (''.join(t.text or '' for t in p.iter(f"{{{self.NS['a']}}}t")) for p in rich.findall('a:p', self.NS))
                result['text'] = '\n'.join(lines)
        return result

    def _title(self, chart: ET.Element, datasets: List[Dict]) -> str:
        """직접 쓴 제목. 비어 있으면 PowerPoint처럼 단일 시리즈의 이름을 쓴다."""
        title = chart.find('c:title', self.NS)
        if title is None and self._flag(chart, 'c:autoTitleDeleted'):
            return ''
        return self._title_text(title) or (datasets[0]['label'] if len(datasets) == 1 else '')

    def _title_text(self, title: Optional[ET.Element]) -> str:
        """제목의 글자. 줄바꿈은 빈칸으로 바꾸고, 셀에서 가져온 제목은 저장된 값을 쓴다."""
        if title is None:
            return ''
        breaks = {f"{{{self.NS['a']}}}{name}" for name in ('p', 'br')}
        text = ''.join(' ' if node.tag in breaks else node.text or '' for node in title.iter()
                       if node.tag in breaks or self._local(node) == 't')
        return ' '.join((text.strip() or title.findtext('.//c:v', '', self.NS)).split())

    def _axes(self, plot_area: ET.Element, group: ET.Element) -> tuple:
        """이 차트 그룹의 (항목 축, 값 축). 산점도와 거품형은 (X축, Y축)이며 c:axId도 이 순서로 적힌다."""
        by_id = {self._value(axis, 'c:axId'): axis for axis in plot_area if self._local(axis) in ('catAx', 'dateAx', 'valAx')}
        owned = [by_id[ref.get('val')] for ref in group.findall('c:axId', self.NS) if ref.get('val') in by_id]
        if self._is_points(group):
            pair = owned if len(owned) == 2 else plot_area.findall('c:valAx', self.NS)
            return (pair[0], pair[-1]) if pair else (None, None)
        value = [axis for axis in owned if self._local(axis) == 'valAx'] + plot_area.findall('c:valAx', self.NS)
        category = ([axis for axis in owned if self._local(axis) != 'valAx'] + plot_area.findall('c:catAx', self.NS)
                    + plot_area.findall('c:dateAx', self.NS))
        return (category[0] if category else None, value[0] if value else None)

    def _is_points(self, group: ET.Element) -> bool:
        return self.CHART_TYPES.get(self._local(group)) in POINT_CHARTS

    def _is_stacked(self, group: ET.Element) -> bool:
        return self._value(group, 'c:grouping') in STACKED

    def _is_deleted(self, axis: Optional[ET.Element]) -> bool:
        return self._flag(axis, 'c:delete')

    def _is_horizontal(self, group: ET.Element) -> bool:
        return self._local(group) in ('barChart', 'bar3DChart') and self._value(group, 'c:barDir') == 'bar'

    def _main_group(self, plot_area: ET.Element, groups: List[ET.Element]) -> ET.Element:
        """
        주 축을 쓰는 그룹. 주 축은 항목 축을 지우지 않은 쌍이고, 둘 다 지웠거나 둘 다 보이면 덱에 먼저 적힌 쌍이다.
        그룹이 적힌 순서는 뜻이 없다. 점의 X축은 항목 축이 아니므로 막대나 선이 있으면 그쪽에서 고른다.
        """
        def rank(group: ET.Element) -> tuple:
            pair = self._axes(plot_area, group)
            return (self.CHART_TYPES[self._local(group)] in ROUND_CHARTS, self._is_points(group), self._is_deleted(pair[0]),
                    [position for position, axis in enumerate(plot_area) if axis in pair])
        return min(groups, key=rank)

    def _own_axes(self, plot_area: ET.Element, group: ET.Element, main: ET.Element, groups: List[ET.Element]) -> Dict[str, Optional[ET.Element]]:
        """
        주 축 말고 이 그룹만 쓰는 축. Chart.js의 축 id로 돌려준다. 덱이 지운 축은 주 축의 눈금을 함께 쓰므로 없다.
        값은 가로 막대에서 x(보조 축은 위), 나머지에서 y(보조 축은 오른쪽)를 따라 놓인다.
        """
        cross, value = self._axes(plot_area, group)
        main_pair = self._axes(plot_area, main)
        along = 'x1' if any(map(self._is_horizontal, groups)) else 'y1'
        wanted = {'x1': cross, 'y1': value} if self._is_points(group) else {along: value}
        own = {key: axis for key, axis in wanted.items()
               if axis is not None and axis not in main_pair and not self._is_deleted(axis)}
        if self._is_points(group) and not self._is_points(main) and along == 'y1' and 'x1' not in own:
            own['xSlots'] = None  # 자기 X축이 없는 점은 1, 2, 3…번째 항목의 자리에 놓인다
        return own

    def _has_unclear_axes(self, plot_area: ET.Element, groups: List[ET.Element], main: ET.Element, placed: List[Dict]) -> bool:
        """주 축과 두 번째 값 축의 규칙으로 정해지지 않는 조합인가. 짐작해서 그리면 값을 남의 눈금으로 읽게 된다."""
        kinds = {self.CHART_TYPES[self._local(group)] for group in groups}
        if kinds <= ROUND_CHARTS:
            return False
        if kinds & ROUND_CHARTS or ('radar' in kinds and (len(kinds) > 1 or any(placed))):
            return True
        directions = {self._is_horizontal(group) for group in groups if self.CHART_TYPES[self._local(group)] == 'bar'}
        if len(directions) > 1:
            return True
        main_cross, main_value = self._axes(plot_area, main)
        horizontal = True in directions
        main_axes = {'x1': main_value if horizontal else main_cross, 'y1': main_cross if horizontal else main_value}
        seen: Dict[str, ET.Element] = {}
        for group, own in zip(groups, placed):
            for key, axis in own.items():
                if seen.setdefault(key, axis) is not axis:
                    return True  # 같은 쪽에 축이 셋이다
                main_axis = main_axes.get(key)
                if main_axis is not None and self._local(main_axis) == 'valAx' and self._is_deleted(main_axis):
                    return True  # 보이는 눈금이 두 번째 것뿐이라 주 축의 값을 그 눈금으로 읽게 된다
            if horizontal and self._is_points(group) and 'y1' not in own:
                return True  # 점이 놓일 높이를 알 수 없다
            value = self._axes(plot_area, group)[1]
            shares_scale = value is not main_value and not {'x1' if horizontal else 'y1'} & own.keys()
            if shares_scale and (self._value(group, 'c:grouping') == 'percentStacked') != (self._value(main, 'c:grouping') == 'percentStacked'):
                return True  # 비율과 숫자는 한 눈금에 놓을 수 없다
        return False

    def _all_axis_titles(self, plot_area: ET.Element, groups: List[ET.Element]) -> List[List]:
        """그리지 않는 차트의 축 제목. 놓인 자리가 없으므로 어느 시리즈의 축인지만 적는다."""
        lines = []
        for axis in plot_area:
            text = self._title_text(self._child(axis, 'c:title')) if self._local(axis) in ('catAx', 'dateAx', 'valAx') else ''
            owners = [self._owners(group) for group in groups if axis in self._axes(plot_area, group)]
            if text and owners:
                lines.append(['Axis of {names}', {'names': ', '.join(owners)}, text])
        return lines

    def _owners(self, group: ET.Element) -> str:
        return ', '.join(self._series_name(series, i) for i, series in enumerate(group.findall('c:ser', self.NS)))

    def _second_category_note(self, plot_area: ET.Element, group: ET.Element, main: ET.Element, labels: List[str]) -> List[List]:
        """두 번째 항목 축은 그리지 않는다. 덱에 보이는 제목과, 주 축과 다른 이름을 표 위에 적을 한 줄로 돌려준다."""
        category, _ = self._axes(plot_area, group)
        if self._is_points(group) or category is None or category is self._axes(plot_area, main)[0]:
            return []
        names = next(filter(None, map(self._categories, group.findall('c:ser', self.NS))), [])
        title = '' if self._is_deleted(category) else self._title_text(self._child(category, 'c:title'))
        parts = [title, ', '.join(names) if names != labels[:len(names)] else '']
        if not any(parts):
            return []
        self.logger.warning('A chart has a second category axis. It is not drawn; View data lists its title and names')
        return [['Second category axis', {'owners': self._owners(group)}, ': '.join(filter(None, parts))]]

    def _scales(self, plot_area: ET.Element, groups: List[ET.Element], main: ET.Element, placed: List[Dict], horizontal: bool,
                datasets: List[Dict], count: int, text: Dict) -> Dict:
        """모든 축의 표시, 범위, 격자선. 값 축의 범위는 그 축을 함께 쓰는 모든 시리즈로 정한다."""
        font, text_color = text['font'], text['color']
        category_axis, value_axis = self._axes(plot_area, main)
        if self._is_points(main):
            category = self._number_scale(category_axis, font, text_color)
            self._format_ticks(category, category_axis, main, False, 'c:xVal')
        else:
            category = self._axis_scale(category_axis, font, text_color)
            # Chart.js는 첫 항목을 위에, PowerPoint의 가로 막대는 아래에 둔다
            category['reverse'] = self._is_reversed(category_axis) != horizontal
            # 덱에서 따로 정하지 않으면 PowerPoint는 첫 점과 마지막 점을 축에서 반 칸 띄운다
            has_bars = any(d['type'] == 'bar' for d in datasets)
            category['offset'] = has_bars or self._value(value_axis, 'c:crossBetween') != 'midCat'
            category['grid']['offset'] = category['offset']
        category['stacked'] = any(map(self._is_stacked, groups))

        def value_scale(key: str, axis: Optional[ET.Element]) -> Dict:
            users = [group for group, own in zip(groups, placed) if (key in own if key[1:] else f'{key}1' not in own)]
            shown = [d for d in datasets if d.get(f'{key[0]}AxisID', key[0]) == key]
            return self._value_scale(axis, sorted(users, key=lambda group: group is not main), shown, font, text_color)

        along, across = ('x', 'y') if horizontal else ('y', 'x')
        scales = {across: category, along: value_scale(along, value_axis)}
        for group, own in zip(groups, placed):
            for key, axis in own.items():
                if key[0] == 'x' and self._is_points(group):
                    scale = self._number_scale(axis, font, text_color)
                    if axis is not None:
                        self._format_ticks(scale, axis, group, False, 'c:xVal')
                    if axis is None:
                        edge = 0.5 if category['offset'] else 0
                        scale.update(display=False, min=1 - edge, max=count + edge, reverse=category['reverse'])
                else:
                    scale = value_scale(key, axis)
                # 격자선은 주 축의 것만 그린다
                scales[key] = {**scale, 'type': 'linear', 'offset': False, 'position': 'top' if key[0] == 'x' else 'right', 'grid': {'display': False}}
        return scales

    def _axis_scale(self, axis: Optional[ET.Element], font: Dict, text_color: str) -> Dict:
        scale: Dict = {
            'display': not self._flag(axis, 'c:delete'),
            'grid': {
                'display': self._child(axis, 'c:majorGridlines') is not None,
                'color': self._with_alpha(text_color, 0.18)
            },
            'ticks': {'font': font, 'color': text_color}
        }
        title = self._child(axis, 'c:title')
        if title is not None:
            text = self._title_text(title)
            scale['title'] = {'display': bool(text), 'text': text, 'font': font, 'color': text_color}
        return scale

    def _is_reversed(self, axis: Optional[ET.Element]) -> bool:
        return self._value(self._child(axis, 'c:scaling'), 'c:orientation') == 'maxMin'

    def _number_scale(self, axis: Optional[ET.Element], font: Dict, text_color: str) -> Dict:
        """숫자 축의 방향과 범위. 직접 정한 최댓값이 없으면 PowerPoint처럼 가장 큰 값 뒤에 여백을 둔다."""
        scale = self._axis_scale(axis, font, text_color)
        scale.update(reverse=self._is_reversed(axis), grace='5%')
        for bound, option in (('c:min', 'min'), ('c:max', 'max')):
            raw = self._value(self._child(axis, 'c:scaling'), bound)
            if raw is not None:
                scale[option] = float(raw)
        return scale

    def _value_scale(self, axis: Optional[ET.Element], groups: List[ET.Element], datasets: List[Dict],
                     font: Dict, text_color: str) -> Dict:
        """값 축 하나. groups와 datasets는 이 축을 쓰는 것만 받는다."""
        percent = any(self._value(group, 'c:grouping') == 'percentStacked' for group in groups)
        scale = self._number_scale(axis, font, text_color)
        # 막대와 영역은 0에서 시작해야 길이가 맞다. 선은 PowerPoint의 자동 축 규칙을 따른다.
        numbers = [v['y'] if isinstance(v, dict) else v for d in datasets for v in d['data'] if v is not None]
        filled = any(d['type'] == 'bar' or d.get('fill') for d in datasets)
        scale['beginAtZero'] = filled or not numbers or max(numbers) - min(numbers) > max(numbers) / 6
        scale['stacked'] = any(map(self._is_stacked, groups))
        self._format_ticks(scale, axis, groups[0], percent, 'c:yVal' if self._is_points(groups[0]) else 'c:val')
        if percent and all('values' in d for d in datasets):
            scale['max'] = 1
        return scale

    # === XML 도우미 ===

    @staticmethod
    def _local(element: ET.Element) -> str:
        return element.tag.split('}')[-1]

    def _child(self, parent: Optional[ET.Element], path: str) -> Optional[ET.Element]:
        return parent.find(path, self.NS) if parent is not None else None

    def _value(self, parent: Optional[ET.Element], path: str) -> Optional[str]:
        found = self._child(parent, path)
        return found.get('val') if found is not None else None

    def _flag(self, parent: Optional[ET.Element], path: str) -> bool:
        """참/거짓 요소. 요소만 있고 val이 없으면 참이다."""
        found = self._child(parent, path)
        return found is not None and found.get('val', '1') in ('1', 'true')

    @staticmethod
    def _linked(number_format: ET.Element) -> bool:
        """원본 데이터의 표시 형식을 따르는가"""
        return number_format.get('sourceLinked') in ('1', 'true')

    def _number_value(self, parent: ET.Element, path: str, default: float) -> float:
        try:
            return float((self._value(parent, path) or '').rstrip('%'))
        except ValueError:
            return float(default)


def _custom_text(dataset: Dict, index: int) -> str:
    """점 하나에 직접 쓴 레이블"""
    point = dataset.get('valueLabels', {}).get('points', {}).get(str(index), {})
    return ' '.join(point.get('text', '').split())


def _in_deck_order(config: Dict) -> List[Dict]:
    """가로 막대는 첫 시리즈를 아래에 그리려고 뒤집어 두었다. 읽을 때는 덱의 차례로 되돌린다."""
    datasets = config['data']['datasets']
    return datasets[::-1] if config['options']['plugins']['legend'].get('reverse') else datasets


def chart_name(config: Dict, language: str = 'en') -> str:
    """차트의 제목. 제목이 없으면 차트의 종류를 쓴다."""
    kinds = {'area' if d['type'] == 'line' and d.get('fill') else d['type'] for d in config['data']['datasets']}
    kind = config['data'].get('kind') or (kinds.pop() if len(kinds) == 1 else 'combined')
    if kind == 'bar' and config['options'].get('indexAxis') != 'y':
        kind = 'column'
    return config['options']['plugins']['title']['text'] or translate(f'{kind.capitalize()} chart', language)


def axis_titles(config: Dict, language: str = 'en') -> List[str]:
    """
    모든 축 제목의 전체 글자. 단위가 적힌 곳이라, 그림에서 …으로 줄어도 표에서는 다 읽혀야 한다.
    같은 방향의 축이 둘이면 어느 시리즈의 축인지도 적는다.
    """
    scales = config['options'].get('scales', {})
    points = config['type'] in POINT_CHARTS
    lines = []
    for key, name, sides in (('x', 'X axis' if points else 'Horizontal axis', ('Bottom axis', 'Top axis')),
                             ('y', 'Y axis' if points else 'Vertical axis', ('Left axis', 'Right axis'))):
        for axis, side in zip((key, f'{key}1'), sides):
            text = scales.get(axis, {}).get('title', {}).get('text')
            heading = translate(name, language)
            if f'{key}1' in scales:
                owned = [d['label'] for d in _in_deck_order(config) if d.get(f'{key}AxisID', key) == axis]
                heading = f"{translate(side, language)} ({', '.join(owned)})"
            if text:
                lines.append(f'{heading}: {text}')
    for name, values, text in config['data'].get('notes', []):
        owners = f" ({values['owners']})" if 'owners' in values else ''
        lines.append(f'{translate(name, language, **values)}{owners}: {text}')
    return lines


def _with_format(config: Dict, dataset: Dict, index: int, value: Optional[float]) -> object:
    """표에 적을 값. 형식이 있으면 통화 기호, 단위, %를 붙이고 소수는 줄이지 않는다. 형식이 없으면 숫자 그대로다."""
    if value is None:
        return None
    labels = dataset.get('valueLabels', {})
    axis = 'xAxisID' if config['options'].get('indexAxis') == 'y' and dataset['type'] not in POINT_CHARTS else 'yAxisID'
    scale = config['options'].get('scales', {}).get(dataset.get(axis, axis[0]), {})
    sections = (dataset.get('pointFormats', {}).get(str(index), dataset.get('format')) or labels.get('format')
                or ('values' not in dataset and scale.get('ticks', {}).get('numberFormat')))
    return show_number(value, sections) if sections else value


def chart_table(config: Dict, language: str = 'en') -> Dict[str, List]:
    """차트의 모든 내용을 표로 바꾼다. 그림에 다 쓰지 못한 이름, 숫자, 직접 쓴 레이블도 여기에서 읽는다."""
    labels = config['data']['labels']
    datasets = _in_deck_order(config)

    def words(*names):
        return [translate(name, language) for name in names]

    def cell(dataset, value, key):
        return show_number(value, dataset[key]) if dataset.get(key) and value is not None else value

    if config['type'] in POINT_CHARTS:
        header = words('Series', 'X', 'Y') + (words('Size') if config['type'] == 'bubble' else [])
        rows = [([d['label'], cell(d, point['x'], 'xFormat'), _with_format(config, d, point['index'], point['y']),
                  cell(d, point.get('size'), 'sizeFormat')][:len(header)]) + [_custom_text(d, point['index'])]
                for d in datasets for point in d['data']]
    else:
        def custom(dataset, index):
            text = _custom_text(dataset, index)
            return text if len(datasets) == 1 else f"{dataset['label']}: {text}"

        outer = config['data'].get('outerLabels', [])
        names = [f'{outer[i]}, {label}' if i < len(outer) and outer[i] else label for i, label in enumerate(labels)]
        header, columns = [''], [names]
        for d in datasets:
            values = d.get('values', d['data']) if d['type'] not in POINT_CHARTS else []
            header.append(d['label'])
            columns.append([_with_format(config, d, i, value) for i, value in enumerate(values)])
            if config['type'] in ROUND_CHARTS:
                total = sum(v or 0 for v in values)
                header.extend(words('Share'))
                columns.append([f'{(v or 0) / total:.1%}' if total else None for v in values])
        rows = [[column[i] if i < len(column) else None for column in columns]
                + ['; '.join(custom(d, i) for d in datasets if d['type'] not in POINT_CHARTS and _custom_text(d, i))]
                for i in range(len(labels))]
        # 막대나 선 위에 겹친 산점도의 점은 항목이 아니라 자기 X값에 속한다
        rows += [[f"X = {point['x']:,.15g}"] + [_with_format(config, d, point['index'], point['y']) if other is d else None for other in datasets]
                 + [_custom_text(d, point['index']) and custom(d, point['index'])]
                 for d in datasets if d['type'] in POINT_CHARTS for point in d['data']]
    if any(row[-1] for row in rows):
        return {'header': header + words('Label'), 'rows': rows}
    return {'header': header, 'rows': [row[:-1] for row in rows]}
