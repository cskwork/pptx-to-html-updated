#!/usr/bin/env python3
"""
Custom Shape Geometry Converter (DrawingML → SVG)
생성일: 2025-01-21
설명: PowerPoint의 커스텀 도형 경로를 SVG 경로로 변환
"""

import html
import math
from typing import Dict, List, Optional, Tuple
from xml.etree import ElementTree as ET


class ShapeGeometryConverter:
    """DrawingML 커스텀 도형을 SVG로 변환하는 클래스"""

    # 사각형과 선은 SVG 없이 CSS나 연결선으로 그린다
    PLAIN_PRESETS = {'rect', 'flowChartProcess', 'actionButtonBlank', 'line', 'straightConnector1', 'bentConnector2', 'bentConnector3'}

    def __init__(self, ns: Dict[str, str], logger=None):
        """
        Args:
            ns: XML 네임스페이스 딕셔너리
            logger: ConversionLogger 인스턴스
        """
        self.ns = ns
        self.logger = logger

        # 프리셋 도형 타입 매핑 (간단한 SVG 경로)
        self.preset_shapes = {
            'ellipse': self._create_ellipse,
            'rtTriangle': self._create_right_triangle,
            'diamond': self._create_diamond,
            'pentagon': self._create_pentagon,
            'hexagon': self._create_hexagon,
            'octagon': self._create_octagon,
            'star5': self._create_star,
            'leftRightArrow': self._create_left_right_arrow,
            'upDownArrow': self._create_up_down_arrow,
            'bentArrow': self._create_bent_arrow,
            'circularArrow': self._create_circular_arrow,
            'flowChartDecision': self._create_diamond,
            'flowChartData': self._create_parallelogram,
            'parallelogram': self._create_parallelogram,
            'flowChartConnector': self._create_ellipse,
            'flowChartExtract': lambda: "M 50 0 L 100 100 L 0 100 Z",
            'flowChartMerge': lambda: "M 0 0 L 100 0 L 50 100 Z",
            'flowChartDelay': lambda: "M 0 0 L 50 0 A 50 50 0 0 1 50 100 L 0 100 Z",
            'flowChartTerminator': self._create_terminator,
            'flowChartDocument': self._create_document,
            'flowChartManualOperation': self._create_manual_operation,
            'smileyFace': self._create_smiley_face,
        }

        # avLst 조정값이 모양을 크게 바꾸는 프리셋
        self.adjustable_presets = {
            'triangle': self._create_triangle,
            'trapezoid': self._create_trapezoid,
            'rightArrow': self._create_right_arrow,
            'stripedRightArrow': self._create_right_arrow,
            'leftArrow': self._create_left_arrow,
            'downArrow': self._create_down_arrow,
            'upArrow': self._create_up_arrow,
            'wedgeRectCallout': self._create_callout,
            'wedgeRoundRectCallout': self._create_callout,
            'chevron': self._create_chevron,
            'homePlate': self._create_home_plate,
            'roundRect': self._create_rounded_rectangle,
            'flowChartAlternateProcess': self._create_rounded_rectangle,
            'round2SameRect': self._create_round2_same_rect,
        }

        # 눈/입을 구멍으로 뚫어야 하는 프리셋
        self.evenodd_presets = {'smileyFace'}

        # 이미 알린 미지원 프리셋 (덱마다 한 번만 경고)

    def extract_custom_geometry(self, sp_pr: ET.Element) -> Optional[Dict[str, object]]:
        """
        커스텀 도형 지오메트리를 SVG 경로로 추출

        Args:
            sp_pr: Shape Properties 엘리먼트

        Returns:
            SVG 경로 문자열 또는 None
        """
        if sp_pr is None:
            return None

        # 1. 커스텀 지오메트리 확인
        cust_geom = sp_pr.find('.//a:custGeom', self.ns)
        if cust_geom is not None:
            svg_geom = self._parse_custom_geometry(cust_geom)
            if svg_geom and self.logger:
                self.logger.increment_custom_shape()
            return svg_geom

        # 2. 프리셋 지오메트리 확인
        prst_geom = sp_pr.find('.//a:prstGeom', self.ns)
        if prst_geom is not None:
            preset_type = prst_geom.get('prst')
            adjustable = self.adjustable_presets.get(preset_type)
            if adjustable is not None:
                width, height = self._shape_extent(sp_pr)
                path = adjustable(self._parse_adjust_values(prst_geom), width, height)
            elif preset_type in self.preset_shapes:
                path = self.preset_shapes[preset_type]()
            else:
                if preset_type not in self.PLAIN_PRESETS and self.logger:
                    self.logger.warning('Shape "{kind}" is not supported yet and is drawn as a rectangle', kind=preset_type)
                return None

            svg_geom = {
                'path': path,
                'view_box': (0.0, 0.0, 100.0, 100.0)
            }
            if preset_type in self.evenodd_presets:
                svg_geom['fill_rule'] = 'evenodd'
            if self.logger:
                self.logger.increment_custom_shape()
                self.logger.debug(f"Converted preset shape: {preset_type}")
            return svg_geom

        return None

    def _parse_adjust_values(self, prst_geom: ET.Element) -> Dict[str, float]:
        """avLst의 조정값 파싱"""
        values: Dict[str, float] = {}
        for gd in prst_geom.findall('.//a:avLst/a:gd', self.ns):
            name = gd.get('name')
            fmla = gd.get('fmla', '')
            if not name or not fmla.startswith('val '):
                continue
            try:
                values[name] = float(fmla[4:])
            except ValueError:
                continue
        return values

    def _shape_extent(self, sp_pr: ET.Element) -> Tuple[float, float]:
        """도형 크기(EMU) 반환"""
        ext = sp_pr.find('.//a:xfrm/a:ext', self.ns)
        if ext is None:
            return 1.0, 1.0
        try:
            return float(ext.get('cx', 1)) or 1.0, float(ext.get('cy', 1)) or 1.0
        except ValueError:
            return 1.0, 1.0

    # 경로 요소 → SVG 명령과 점의 수
    POINT_COMMANDS = {'moveTo': ('M', 1), 'lnTo': ('L', 1), 'quadBezTo': ('Q', 2), 'cubicBezTo': ('C', 3)}

    def _parse_custom_geometry(self, cust_geom: ET.Element) -> Optional[Dict[str, object]]:
        """
        커스텀 지오메트리 XML을 SVG 경로로 변환

        Args:
            cust_geom: custGeom 엘리먼트

        Returns:
            SVG 경로 문자열
        """
        path_list = cust_geom.find('.//a:pathLst', self.ns)
        if path_list is None:
            return None

        svg_commands = []
        min_x = float('inf')
        min_y = float('inf')
        max_x = float('-inf')
        max_y = float('-inf')
        current = [0.0, 0.0]

        def update_bounds(x: float, y: float):
            nonlocal min_x, min_y, max_x, max_y
            current[:] = [x, y]
            min_x = min(min_x, x)
            min_y = min(min_y, y)
            max_x = max(max_x, x)
            max_y = max(max_y, y)

        for path in path_list.findall('.//a:path', self.ns):
            # 경로 명령 파싱
            for element in path:
                tag = element.tag.replace(f"{{{self.ns['a']}}}", "")

                if tag in self.POINT_COMMANDS:
                    letter, count = self.POINT_COMMANDS[tag]
                    points = element.findall('.//a:pt', self.ns)
                    if len(points) != count:
                        continue
                    numbers = [_coordinate(pt.get(axis, '0')) for pt in points for axis in ('x', 'y')]
                    if None in numbers:
                        # 덱의 글자를 그대로 옮기면 SVG 속성을 벗어날 수 있으므로 숫자만 받는다
                        if self.logger:
                            self.logger.warning("Shape outline skipped: its points are defined by formulas")
                        return {'path': '', 'view_box': (0.0, 0.0, 100.0, 100.0)}
                    for x, y in zip(numbers[::2], numbers[1::2]):
                        update_bounds(x, y)
                    svg_commands.append(f"{letter} {' '.join(f'{number:.10g}' for number in numbers)}")

                elif tag == 'arcTo':
                    # A (Arc)
                    try:
                        radii = float(element.get('wR', 0)), float(element.get('hR', 0))
                        angles = float(element.get('stAng', 0)) / 60000, float(element.get('swAng', 0)) / 60000
                    except ValueError:
                        if self.logger:
                            self.logger.warning("Curve skipped: its size is defined by a formula")
                        continue
                    if radii[0] and radii[1]:
                        command, end_x, end_y = arc_to_svg(*current, *radii, *angles)
                        svg_commands.append(command)
                        update_bounds(end_x, end_y)

                elif tag == 'close':
                    # Z (Close path)
                    svg_commands.append("Z")

        if svg_commands:
            if min_x == float('inf') or min_y == float('inf'):
                min_x = min_y = 0.0
                max_x = max_y = 100.0

            # 경로가 도형을 다 채우지 않을 수 있으므로 선언된 좌표계가 있으면 그것을 쓴다
            first = path_list.find('a:path', self.ns)
            declared = _coordinate(first.get('w', 0)) or 0.0, _coordinate(first.get('h', 0)) or 0.0
            if declared[0] > 0 and declared[1] > 0:
                return {'path': ' '.join(svg_commands), 'view_box': (0.0, 0.0) + declared}

            width = max(max_x - min_x, 1.0)
            height = max(max_y - min_y, 1.0)

            return {
                'path': ' '.join(svg_commands),
                'view_box': (min_x, min_y, width, height)
            }

        return None

    # === 프리셋 도형 생성 메서드 ===

    @staticmethod
    def _corner_radii(adjust: Dict[str, float], name: str, width: float, height: float) -> Tuple[float, float]:
        """짧은 변 기준의 모서리 반지름을 100x100 좌표의 (rx, ry)로 변환"""
        radius = min(width, height) * max(0.0, min(adjust.get(name, 16667.0), 50000.0)) / 100000.0
        return radius / width * 100.0, radius / height * 100.0

    def _create_rounded_rectangle(self, adjust: Dict[str, float], width: float, height: float) -> str:
        """둥근 직사각형 SVG 경로. 가로로 길어도 모서리는 원호를 유지한다."""
        rx, ry = self._corner_radii(adjust, 'adj', width, height)
        corner = f"A {rx:.3f} {ry:.3f} 0 0 1"
        return (
            f"M {rx:.3f} 0 L {100 - rx:.3f} 0 {corner} 100 {ry:.3f} L 100 {100 - ry:.3f} "
            f"{corner} {100 - rx:.3f} 100 L {rx:.3f} 100 {corner} 0 {100 - ry:.3f} L 0 {ry:.3f} {corner} {rx:.3f} 0 Z"
        )

    def _create_ellipse(self) -> str:
        """타원 SVG 경로"""
        return "M 50 0 A 50 50 0 1 1 50 100 A 50 50 0 1 1 50 0 Z"

    def _create_triangle(self, adjust: Dict[str, float], width: float, height: float) -> str:
        """삼각형 SVG 경로 (adj 값이 꼭짓점의 가로 위치)"""
        apex = max(0.0, min(adjust.get('adj', 50000.0), 100000.0)) / 1000.0
        return f"M {apex:.3f} 0 L 100 100 L 0 100 Z"

    def _create_trapezoid(self, adjust: Dict[str, float], width: float, height: float) -> str:
        """사다리꼴 SVG 경로"""
        inset = min(50.0, min(width, height) * max(0.0, adjust.get('adj', 25000.0)) / 100000.0 / width * 100.0)
        return f"M {inset:.3f} 0 L {100 - inset:.3f} 0 L 100 100 L 0 100 Z"

    def _create_right_triangle(self) -> str:
        """직각 삼각형 SVG 경로"""
        return "M 0 0 L 100 100 L 0 100 Z"

    def _create_diamond(self) -> str:
        """마름모 SVG 경로"""
        return "M 50 0 L 100 50 L 50 100 L 0 50 Z"

    def _create_pentagon(self) -> str:
        """오각형 SVG 경로"""
        return "M 50 0 L 100 38 L 82 100 L 18 100 L 0 38 Z"

    def _create_hexagon(self) -> str:
        """육각형 SVG 경로"""
        return "M 50 0 L 93 25 L 93 75 L 50 100 L 7 75 L 7 25 Z"

    def _create_octagon(self) -> str:
        """팔각형 SVG 경로"""
        return "M 30 0 L 70 0 L 100 30 L 100 70 L 70 100 L 30 100 L 0 70 L 0 30 Z"

    def _create_star(self) -> str:
        """별 (5개 꼭지점) SVG 경로"""
        return "M 50 0 L 61 35 L 98 35 L 68 57 L 79 91 L 50 70 L 21 91 L 32 57 L 2 35 L 39 35 Z"

    @staticmethod
    def _arrow_points(adjust: Dict[str, float], length: float, thickness: float) -> List[Tuple[float, float]]:
        """오른쪽을 향한 화살표의 꼭짓점 (adj1: 몸통 굵기, adj2: 머리 길이)"""
        half = max(0.0, min(adjust.get('adj1', 50000.0), 100000.0)) / 2000.0
        head = min(length, min(length, thickness) * max(0.0, adjust.get('adj2', 50000.0)) / 100000.0)
        neck = 100.0 - head / length * 100.0
        return [(0, 50 - half), (neck, 50 - half), (neck, 0), (100, 50), (neck, 100), (neck, 50 + half), (0, 50 + half)]

    @staticmethod
    def _polygon(points: List[Tuple[float, float]]) -> str:
        return 'M ' + ' L '.join(f"{x:.3f} {y:.3f}" for x, y in points) + ' Z'

    def _create_right_arrow(self, adjust: Dict[str, float], width: float, height: float) -> str:
        return self._polygon(self._arrow_points(adjust, width, height))

    def _create_left_arrow(self, adjust: Dict[str, float], width: float, height: float) -> str:
        return self._polygon([(100 - x, y) for x, y in self._arrow_points(adjust, width, height)])

    def _create_down_arrow(self, adjust: Dict[str, float], width: float, height: float) -> str:
        return self._polygon([(y, x) for x, y in self._arrow_points(adjust, height, width)])

    def _create_up_arrow(self, adjust: Dict[str, float], width: float, height: float) -> str:
        return self._polygon([(y, 100 - x) for x, y in self._arrow_points(adjust, height, width)])

    def _create_callout(self, adjust: Dict[str, float], width: float, height: float) -> str:
        """말풍선 SVG 경로 (adj1, adj2: 중심에서 꼬리 끝까지의 거리)"""
        tip_x = 50 + adjust.get('adj1', -20833.0) / 1000.0
        tip_y = 50 + adjust.get('adj2', 62500.0) / 1000.0
        # 꼬리는 끝점이 더 멀리 나간 쪽 변의 끝점에 가까운 절반에서 나온다
        corners = [(0, 0), (100, 0), (100, 100), (0, 100)]
        horizontal = abs(tip_x - 50) > abs(tip_y - 50)
        near = (tip_y if horizontal else tip_x) > 50
        low, high = (58.0, 83.0) if near else (17.0, 42.0)
        if horizontal:
            side, tail = (1, [(100, low), (tip_x, tip_y), (100, high)]) if tip_x > 50 else (
                3, [(0, high), (tip_x, tip_y), (0, low)])
        else:
            side, tail = (0, [(low, 0), (tip_x, tip_y), (high, 0)]) if tip_y < 50 else (
                2, [(high, 100), (tip_x, tip_y), (low, 100)])
        return self._polygon(corners[:side + 1] + tail + corners[side + 1:])

    def _create_left_right_arrow(self) -> str:
        """양방향 화살표 (좌우) SVG 경로"""
        return "M 30 30 L 70 30 L 70 10 L 100 50 L 70 90 L 70 70 L 30 70 L 30 90 L 0 50 L 30 10 Z"

    def _create_up_down_arrow(self) -> str:
        """양방향 화살표 (상하) SVG 경로"""
        return "M 30 30 L 30 70 L 10 70 L 50 100 L 90 70 L 70 70 L 70 30 L 90 30 L 50 0 L 10 30 Z"

    def _create_bent_arrow(self) -> str:
        """구부러진 화살표 SVG 경로"""
        return "M 0 50 L 50 50 L 50 30 L 50 10 L 100 50 L 50 90 L 50 70 L 20 70 L 20 50 Z"

    def _create_circular_arrow(self) -> str:
        """원형 화살표 SVG 경로"""
        return "M 50 10 A 40 40 0 1 1 49 10 L 60 0 L 70 10 L 60 20 Z"

    def _create_parallelogram(self) -> str:
        """평행사변형 SVG 경로"""
        return "M 20 0 L 100 0 L 80 100 L 0 100 Z"

    def _create_terminator(self) -> str:
        """터미네이터 (플로우차트) SVG 경로"""
        return "M 20 0 L 80 0 Q 100 0 100 50 Q 100 100 80 100 L 20 100 Q 0 100 0 50 Q 0 0 20 0 Z"

    def _create_document(self) -> str:
        """문서 (플로우차트) SVG 경로"""
        return "M 0 0 L 100 0 L 100 85 Q 75 100 50 85 Q 25 70 0 85 Z"

    def _create_manual_operation(self) -> str:
        """수작업 (플로우차트) SVG 경로"""
        return "M 0 0 L 100 0 L 80 100 L 20 100 Z"

    def _create_chevron(self, adjust: Dict[str, float], width: float, height: float) -> str:
        """셔브론 화살표 SVG 경로 (adj 값이 꺾이는 깊이를 결정)"""
        shortest = min(width, height) or 1.0
        max_adj = 100000.0 * width / shortest
        value = max(0.0, min(adjust.get('adj', 50000.0), max_adj))
        inset = (shortest * value / 100000.0) / width * 100.0
        return (
            f"M 0 0 L {100 - inset:.3f} 0 L 100 50 L {100 - inset:.3f} 100 "
            f"L 0 100 L {inset:.3f} 50 Z"
        )

    def _create_home_plate(self, adjust: Dict[str, float], width: float, height: float) -> str:
        """오각형 화살표 배너 SVG 경로 (adj 값이 뾰족한 부분의 길이를 결정)"""
        tip = min(width, height) * max(0.0, adjust.get('adj', 50000.0)) / 100000.0
        shoulder = max(0.0, 100.0 - tip / width * 100.0)
        return f"M 0 0 L {shoulder:.3f} 0 L 100 50 L {shoulder:.3f} 100 L 0 100 Z"

    def _create_smiley_face(self) -> str:
        """웃는 얼굴 SVG 경로 (evenodd로 눈/입을 비운다)"""
        return (
            "M 50 0 A 50 50 0 1 1 50 100 A 50 50 0 1 1 50 0 Z "
            "M 33 25 A 6 8 0 1 1 33 41 A 6 8 0 1 1 33 25 Z "
            "M 67 25 A 6 8 0 1 1 67 41 A 6 8 0 1 1 67 25 Z "
            "M 22 60 Q 50 90 78 60 Q 50 78 22 60 Z"
        )

    def _create_round2_same_rect(self, adjust: Dict[str, float], width: float, height: float) -> str:
        """위쪽 모서리만 둥근 직사각형 SVG 경로"""
        rx, ry = self._corner_radii(adjust, 'adj1', width, height)
        corner = f"A {rx:.3f} {ry:.3f} 0 0 1"
        return f"M 0 100 L 0 {ry:.3f} {corner} {rx:.3f} 0 L {100 - rx:.3f} 0 {corner} 100 {ry:.3f} L 100 100 Z"

    def build_svg(self, geometry: Dict, fill: Dict, border: Dict, uid: str, image: Optional[Dict] = None) -> str:
        """도형 윤곽을 SVG로 그린다. uid는 문서 안에서 겹치지 않는 이름이다."""
        path, view_box = geometry['path'], geometry['view_box']
        stroke_width = float(border.get('width') or 0)
        definitions, fill_value = '', 'none'
        if fill.get('type') == 'solid':
            fill_value = fill['color']
        elif fill.get('type') == 'gradient' and fill.get('gradient'):
            definitions, fill_value = svg_gradient(fill, f'fill{uid}'), f'url(#fill{uid})'
        image_markup = self._clipped_image(image, path, view_box, f'clip{uid}') if image else ''

        # 보이지도 않고 그림도 없는 도형은 SVG 자체를 생략
        if not image_markup and fill_value == 'none' and not stroke_width:
            return ''

        stroke = f' stroke="{border["color"]}" stroke-width="{stroke_width:.2f}"' if stroke_width else ''
        dash = {'dotted': (1, 2), 'dashed': (4, 3)}.get(border.get('style', 'solid'))
        if stroke and dash:
            stroke += f' stroke-dasharray="{stroke_width * dash[0]:.2f} {stroke_width * dash[1]:.2f}"'
        fill_rule = f' fill-rule="{geometry["fill_rule"]}"' if geometry.get('fill_rule') else ''
        return (
            f'<svg class="ppt-shape" viewBox="{" ".join(f"{n:g}" for n in view_box)}" preserveAspectRatio="none">'
            f'{definitions}{image_markup}<path d="{path}" fill="{fill_value}"{stroke}{fill_rule} /></svg>'
        )

    @staticmethod
    def _clipped_image(image: Dict, path: str, view_box, clip_id: str) -> str:
        """도형 경로로 잘라낸 그림 채우기"""
        crop = image.get('crop') or {}
        left, top = crop.get('l', 0.0), crop.get('t', 0.0)
        x, y, box_width, box_height = view_box
        width = box_width / max(0.0001, 1.0 - left - crop.get('r', 0.0))
        height = box_height / max(0.0001, 1.0 - top - crop.get('b', 0.0))
        label = f' role="img" aria-label="{html.escape(image["alt"], quote=True)}"' if image.get('alt') else ''
        return (
            f'<defs><clipPath id="{clip_id}"><path d="{path}" /></clipPath></defs>'
            f'<image href="{image["href"]}" x="{x - left * width:.4f}" y="{y - top * height:.4f}" '
            f'width="{width:.4f}" height="{height:.4f}" preserveAspectRatio="none" '
            f'clip-path="url(#{clip_id})"{label} />'
        )


def _coordinate(raw: object) -> Optional[float]:
    """덱에 적힌 좌표를 유한한 숫자로 읽는다. 수식 이름이나 다른 글자는 None."""
    try:
        number = float(raw)
    except (TypeError, ValueError):
        return None
    return number if math.isfinite(number) else None


def svg_gradient(fill: Dict, gradient_id: str) -> str:
    """그라디언트 채우기를 SVG 정의로 변환 (각도는 DrawingML 기준: 0도가 왼쪽→오른쪽)"""
    stops = ''.join(f'<stop offset="{pos * 100:.2f}%" stop-color="{color}" />' for pos, color in fill['gradient'])
    if fill.get('gradient_type', 'linear') != 'linear':
        return f'<defs><radialGradient id="{gradient_id}">{stops}</radialGradient></defs>'
    angle = math.radians(fill.get('gradient_angle', 0))
    dx, dy = math.cos(angle) / 2, math.sin(angle) / 2
    # 45도에서 모서리까지 닿도록 단위 사각형의 가장자리로 늘린다
    reach = abs(math.cos(angle)) + abs(math.sin(angle))
    points = (0.5 - dx * reach, 0.5 - dy * reach, 0.5 + dx * reach, 0.5 + dy * reach)
    x1, y1, x2, y2 = (f'{value:.4f}' for value in points)
    return (f'<defs><linearGradient id="{gradient_id}" x1="{x1}" y1="{y1}" x2="{x2}" y2="{y2}">'
            f'{stops}</linearGradient></defs>')


def arc_to_svg(x: float, y: float, width_radius: float, height_radius: float,
               start_deg: float, sweep_deg: float) -> Tuple[str, float, float]:
    """DrawingML arcTo를 SVG A 명령과 끝점으로 변환"""
    def parametric(degrees: float) -> float:
        # DrawingML 각도는 눈에 보이는 각도라 타원에서는 매개변수 각도로 바꿔야 한다
        angle = math.radians(degrees)
        return math.atan2(width_radius * math.sin(angle), height_radius * math.cos(angle))

    start = parametric(start_deg)
    center_x, center_y = x - width_radius * math.cos(start), y - height_radius * math.sin(start)
    commands = []
    # SVG 호 하나로는 한 바퀴를 그릴 수 없으므로 반으로 나눈다
    parts = 2 if abs(sweep_deg) > 180 else 1
    for step in range(1, parts + 1):
        end = parametric(start_deg + sweep_deg * step / parts)
        x, y = center_x + width_radius * math.cos(end), center_y + height_radius * math.sin(end)
        commands.append(f"A {width_radius:g} {height_radius:g} 0 0 {1 if sweep_deg > 0 else 0} {x:.2f} {y:.2f}")
    return ' '.join(commands), x, y
