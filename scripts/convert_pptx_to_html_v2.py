#!/usr/bin/env python3
"""
Enhanced PowerPoint to HTML Converter - Phase 2
생성일: 2025-01-21
설명: .pptx의 OOXML을 직접 읽어 브라우저용 HTML/CSS/JS 묶음으로 변환
"""

import argparse
import sys
import zipfile
import re
from collections import Counter
from pathlib import Path
import colorsys
import json
import html
import math
from typing import Dict, List, Tuple, Optional
import xml.etree.ElementTree as ET

# 패키지로 불러와도(from scripts...) 형제 모듈을 찾을 수 있어야 한다
sys.path.insert(0, str(Path(__file__).resolve().parent))

# 모듈 임포트
from number_format import show_number
from logger import ConversionLogger, LogLevel
from animation_handler import AnimationHandler, animation_css, shadow_css
from bundle import build_page, build_stylesheet, viewer_script, vendor_chart_script, write_single_file
from chart_extractor import ChartExtractor, axis_titles, chart_name, chart_table
from font_manager import FontManager, css_family_name
from links import anchor_attributes, file_url, safe_external_url, slide_jump
from package_paths import rels_path_for, resolve_target
from placeholders import PlaceholderContext, base_type, placeholder_of
from shape_geometry import ShapeGeometryConverter, svg_gradient
from smartart_parser import extract_nodes, render_nodes
from text_styles import autofit_scale, level_layers, merge_layers, readable_bullet
from theme import (
    GRID_TABLE_STYLE, NO_TABLE_STYLE, PRESET_COLORS, Theme, builtin_table_style, color_map_override, hex_color
)

REL_NS = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'

# 확장자 → (HTML MIME, 브라우저 재생 가능 여부)
MEDIA_TYPES = {
    '.mp4': ('video/mp4', True), '.m4v': ('video/mp4', True), '.webm': ('video/webm', True),
    '.mov': ('video/quicktime', True), '.avi': ('video/x-msvideo', False), '.wmv': ('video/x-ms-wmv', False),
    '.mp3': ('audio/mpeg', True), '.m4a': ('audio/mp4', True), '.wav': ('audio/wav', True),
    '.ogg': ('audio/ogg', True), '.wma': ('audio/x-ms-wma', False), '.mid': ('audio/midi', False),
}
UNSUPPORTED_IMAGES = {'.emf', '.wmf', '.tif', '.tiff', '.wdp'}


class InputError(Exception):
    """변환을 시작할 수 없는 입력. 메시지를 사용자에게 그대로 보여 준다."""


def check_presentation(path: Path) -> None:
    """변환 전에 파일 종류를 확인하고 이유가 담긴 InputError를 던진다"""
    if not path.is_file():
        raise InputError(f"File not found: {path}")
    with path.open('rb') as stream:
        signature = stream.read(8)
    if signature == b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1':
        raise InputError("This is an old .ppt file or a password-protected deck. "
                         "Open it in PowerPoint, remove the password if there is one, and save it as .pptx.")
    try:
        with zipfile.ZipFile(path) as package:
            names = set(package.namelist())
    except (zipfile.BadZipFile, OSError):
        raise InputError("This file is not a PowerPoint .pptx deck, or it is damaged.")
    if 'ppt/presentation.xml' not in names:
        raise InputError("This file has no PowerPoint slides in it. Choose a .pptx deck.")


class EnhancedPPTXToHTMLV2:
    """Phase 2 기능을 포함한 향상된 PPTX to HTML 변환기"""

    def __init__(self, pptx_path, output_dir=None, dpi=150, log_file=None, skip_hidden=False,
                 on_progress=None):
        """
        Args:
            pptx_path: PPTX 파일 경로
            output_dir: 출력 디렉토리 (기본값: PPTX 파일과 같은 위치)
            dpi: 이전 버전 호환용. 그림은 항상 원본 해상도로 복사하므로 결과가 달라지지 않는다.
            log_file: 로그 파일 경로 (옵션)
            skip_hidden: PowerPoint에서 숨긴 슬라이드를 결과에서 뺀다
            on_progress: 슬라이드마다 (번호, 전체 장수)로 부르는 함수 (옵션)
        """
        self.pptx_path = Path(pptx_path)
        self.output_dir = Path(output_dir) if output_dir else self.pptx_path.parent
        self.output_dir.mkdir(parents=True, exist_ok=True)
        self.image_dpi = dpi
        self.skip_hidden = skip_hidden
        self.on_progress = on_progress or (lambda number, total: None)
        self.layout_dpi = 96  # 브라우저 렌더링을 위한 고정 DPI

        # 로거 초기화
        self.logger = ConversionLogger(Path(log_file) if log_file else None, LogLevel.INFO)

        self.slides_data = []
        self.slide_size = {'width': 10080000, 'height': 7560000}  # 기본 16:9 EMU

        # XML 네임스페이스
        self.ns = {
            'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
            'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
            'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
            'pic': 'http://schemas.openxmlformats.org/drawingml/2006/picture',
            'dsp': 'http://schemas.microsoft.com/office/drawing/2008/diagram',
            'p14': 'http://schemas.microsoft.com/office/powerpoint/2010/main',
            'rel': 'http://schemas.openxmlformats.org/package/2006/relationships',
            'c': 'http://schemas.openxmlformats.org/drawingml/2006/chart'
        }

        # 관계 파일 캐시
        self.rels_cache = {}

        # 차트 카운터
        self.chart_counter = 0
        self.z_index_counter = 1
        self.slide_number = 0
        self.slide_count = 0
        self.slide_numbers: Dict[str, int] = {}
        self.theme = Theme()
        self.theme_colors = self.theme.colors()
        self.theme_fonts = self.theme.fonts
        self.theme_line_widths: List[float] = []
        self.theme_cache: Dict[str, Theme] = {}
        self.part_cache: Dict[str, Optional[ET.Element]] = {}
        self.media_cache: Dict[str, str] = {}
        self.default_text_style: Optional[ET.Element] = None
        self.placeholders = PlaceholderContext()
        self.languages: Counter = Counter()
        self.font_stacks: Dict[str, str] = {}
        self.table_styles: Dict[str, ET.Element] = {}

    # === 유틸리티 메서드 ===

    @staticmethod
    def emu_to_px(emu: int, dpi: int = 96) -> float:
        """EMU를 픽셀로 변환 (DPI 반영)"""
        return (emu / 914400) * dpi

    def emu_to_layout_px(self, emu: int) -> float:
        """EMU를 픽셀로 변환 (레이아웃 DPI 사용)"""
        return self.emu_to_px(emu, self.layout_dpi)

    def _next_z_index(self) -> int:
        """다음 z-index 값 반환"""
        value = self.z_index_counter
        self.z_index_counter += 1
        return value

    def _resolve_typeface(self, typeface: Optional[str]) -> Optional[str]:
        """+mj-lt / +mn-lt 테마 참조를 실제 폰트 이름으로 치환"""
        if not typeface:
            return None
        if typeface.startswith('+mj'):
            return self.theme_fonts.get('major')
        if typeface.startswith('+mn'):
            return self.theme_fonts.get('minor')
        return typeface

    def _part(self, zip_ref, path: Optional[str]) -> Optional[ET.Element]:
        """패키지 파트를 한 번만 파싱한다"""
        if path is None:
            return None
        if path not in self.part_cache:
            try:
                self.part_cache[path] = ET.fromstring(zip_ref.read(path))
            except (KeyError, ET.ParseError) as exc:
                self.logger.warning('Part of the deck could not be read: {name}', exception=exc, name=path)
                self.part_cache[path] = None
        return self.part_cache[path]

    def _related_part(self, zip_ref, part_path: Optional[str], kind: str) -> Optional[str]:
        """파트에 연결된 첫 번째 '/kind' 관계의 경로"""
        if part_path is None or rels_path_for(part_path) not in zip_ref.NameToInfo:
            return None
        rels = self.get_relationships(zip_ref, rels_path_for(part_path))
        for rel in (rels if rels is not None else ()):
            if rel.get('Type', '').endswith(f'/{kind}') and rel.get('Target'):
                return resolve_target(rels_path_for(part_path), rel.get('Target'))
        return None

    def _apply_theme(self, zip_ref, master_path: Optional[str], *parts: Optional[ET.Element]) -> Optional[str]:
        """마스터의 테마를 현재 테마로 삼고 색 대응표를 적용한다. 테마 경로를 돌려준다."""
        theme_path = (self._related_part(zip_ref, master_path, 'theme')
                      or self._related_part(zip_ref, 'ppt/presentation.xml', 'theme'))
        if theme_path not in self.theme_cache:
            self.theme_cache[theme_path] = Theme(self._part(zip_ref, theme_path))
        self.theme = self.theme_cache[theme_path]

        master_xml = self._part(zip_ref, master_path)
        master_map = master_xml.find('p:clrMap', self.ns) if master_xml is not None else None
        self.theme_colors = self.theme.colors(master_map, *(color_map_override(part) for part in parts))
        self.theme_fonts = self.theme.fonts
        self.theme_line_widths = [self.emu_to_layout_px(w) for w in self.theme.line_widths_emu]
        return theme_path

    def color_to_hex(self, color_elem) -> str:
        """색상 엘리먼트를 hex 코드로 변환"""
        if color_elem is None:
            return '#000000'

        resolved = self._resolve_color(color_elem, self.theme_colors)
        return resolved or '#000000'

    @staticmethod
    def _clamp_color(value: float) -> int:
        """0-255 범위로 색상 값 클램프"""
        return max(0, min(255, int(round(value))))

    @staticmethod
    def _to_linear(channel: float) -> float:
        return channel / 12.92 if channel <= 0.04045 else ((channel + 0.055) / 1.055) ** 2.4

    @staticmethod
    def _to_srgb(channel: float) -> float:
        channel = min(1.0, max(0.0, channel))
        return channel * 12.92 if channel <= 0.0031308 else 1.055 * channel ** (1 / 2.4) - 0.055

    def _apply_color_modifiers(self, base_hex: str, modifier_elem: ET.Element) -> str:
        """색상 수정 요소(lumMod, hueOff, tint 등)를 문서 순서대로 적용"""
        base_hex = base_hex.lstrip('#') or '000000'
        r = int(base_hex[0:2], 16) / 255.0
        g = int(base_hex[2:4], 16) / 255.0
        b = int(base_hex[4:6], 16) / 255.0
        alpha = 1.0

        hsl_ops = {'hueMod', 'hueOff', 'satMod', 'satOff', 'lumMod', 'lumOff'}

        for child in list(modifier_elem):
            tag = self._strip_namespace(child.tag)
            val_attr = child.get('val')
            if val_attr is None:
                continue
            try:
                raw_val = int(val_attr)
            except ValueError:
                continue

            if tag in hsl_ops:
                hue, lum, sat = colorsys.rgb_to_hls(r, g, b)
                if tag == 'hueMod':
                    hue = (hue * (raw_val / 100000)) % 1.0
                elif tag == 'hueOff':
                    # ST_Angle: 60000분의 1도
                    hue = (hue + raw_val / 60000 / 360.0) % 1.0
                elif tag == 'satMod':
                    sat = sat * (raw_val / 100000)
                elif tag == 'satOff':
                    sat = sat + raw_val / 100000
                elif tag == 'lumMod':
                    lum = lum * (raw_val / 100000)
                elif tag == 'lumOff':
                    lum = lum + raw_val / 100000
                r, g, b = colorsys.hls_to_rgb(hue, min(1.0, max(0.0, lum)), min(1.0, max(0.0, sat)))
            elif tag in ('tint', 'shade'):
                # 흰색/검은색과의 혼합은 sRGB가 아니라 선형 빛 세기에서 계산한다
                ratio = raw_val / 100000
                white = 1 - ratio if tag == 'tint' else 0.0
                r, g, b = (self._to_srgb(self._to_linear(c) * ratio + white) for c in (r, g, b))
            elif tag == 'alpha':
                alpha = raw_val / 100000
            elif tag == 'alphaOff':
                alpha += raw_val / 100000

        hex_color = (
            f"#{self._clamp_color(r * 255):02X}"
            f"{self._clamp_color(g * 255):02X}"
            f"{self._clamp_color(b * 255):02X}"
        )
        alpha = min(1.0, max(0.0, alpha))
        if alpha < 1.0:
            hex_color += f"{self._clamp_color(alpha * 255):02X}"
        return hex_color

    def _resolve_color(self, color_elem: ET.Element, theme_map: Dict[str, str]) -> Optional[str]:
        """색상 요소를 실제 HEX 값으로 해석"""
        # 직접 SRGB 값
        srgb = color_elem.find('.//a:srgbClr', self.ns)
        if srgb is not None and srgb.get('val'):
            return self._apply_color_modifiers(hex_color(srgb.get('val')), srgb)

        # 테마 색상
        scheme = color_elem.find('.//a:schemeClr', self.ns)
        if scheme is not None:
            scheme_name = scheme.get('val', '')
            base_hex = theme_map.get(scheme_name, theme_map.get(scheme_name.lower()))
            if base_hex:
                return self._apply_color_modifiers(base_hex.lstrip('#'), scheme)

        # 시스템 색상
        sys_clr = color_elem.find('.//a:sysClr', self.ns)
        if sys_clr is not None:
            return self._apply_color_modifiers(hex_color(sys_clr.get('lastClr')), sys_clr)

        # 미리 설정된 색상
        prst = color_elem.find('.//a:prstClr', self.ns)
        if prst is not None and prst.get('val'):
            base_hex = PRESET_COLORS.get(prst.get('val'), '#000000')
            return self._apply_color_modifiers(base_hex.lstrip('#'), prst)

        return None

    def _ensure_position_defaults(self, position: Optional[Dict]) -> Dict:
        """위치 정보에 기본 피벗/회전 값을 보장"""
        if position is None:
            return {'x': 0.0, 'y': 0.0, 'width': 0.0, 'height': 0.0, 'rotation': 0.0,
                    'pivot_x': 0.0, 'pivot_y': 0.0}

        position.setdefault('x', 0.0)
        position.setdefault('y', 0.0)
        position.setdefault('width', 0.0)
        position.setdefault('height', 0.0)
        position.setdefault('rotation', 0.0)

        width = self._safe_dimension(position.get('width'))
        height = self._safe_dimension(position.get('height'))

        if position.get('pivot_x') is None:
            position['pivot_x'] = position['x'] + width / 2.0
        if position.get('pivot_y') is None:
            position['pivot_y'] = position['y'] + height / 2.0

        return position

    def _align_position_to_pivot(self, position: Dict) -> Dict:
        """피벗 기준으로 좌상단 좌표를 재조정"""
        position = self._ensure_position_defaults(position)
        width = self._safe_dimension(position.get('width'))
        height = self._safe_dimension(position.get('height'))
        pivot_x = position.get('pivot_x', 0.0)
        pivot_y = position.get('pivot_y', 0.0)
        position['x'] = pivot_x - width / 2.0
        position['y'] = pivot_y - height / 2.0
        return position

    def get_relationships(self, zip_ref, rels_path):
        """관계 파일 파싱 및 캐싱"""
        if rels_path in self.rels_cache:
            return self.rels_cache[rels_path]

        try:
            rels_content = zip_ref.read(rels_path)
            rels_tree = ET.fromstring(rels_content)
            self.rels_cache[rels_path] = rels_tree
            return rels_tree
        except Exception as e:
            self.logger.error('Part of the deck could not be read: {name}', exception=e, name=rels_path)
            return None

    def resolve_relationship(self, zip_ref, rels_path, rel_id):
        """관계 ID를 (타겟, 유형)으로 해결. 패키지 안의 파트는 ZIP 경로, 외부 링크는 원래 주소."""
        rels_tree = self.get_relationships(zip_ref, rels_path)
        if rels_tree is None:
            return None, None

        for rel in rels_tree.findall('.//rel:Relationship', self.ns):
            if rel.get('Id') == rel_id:
                target = rel.get('Target', '')
                if rel.get('TargetMode') != 'External':
                    target = resolve_target(rels_path, target)
                return target, rel.get('Type')

        return None, None

    def _resolve_link(self, hlink: Optional[ET.Element], zip_ref, rels_path) -> Optional[Dict]:
        """a:hlinkClick을 슬라이드 이동 또는 안전한 외부 주소로 해석"""
        if hlink is None or not zip_ref or not rels_path:
            return None

        jump = slide_jump(hlink.get('action', ''), self.slide_number, self.slide_count)
        if jump:
            return {'slide': jump}
        rel_id = hlink.get(f'{REL_NS}id')
        target, _ = self.resolve_relationship(zip_ref, rels_path, rel_id) if rel_id else (None, None)
        if not target:
            return None
        if target in self.slide_numbers:
            return {'slide': self.slide_numbers[target]}
        if target in zip_ref.NameToInfo or target.startswith('ppt/'):
            # 숨겨서 제외한 슬라이드나 포함 파일로 가는 링크는 결과에 대상이 없다
            return None
        url = safe_external_url(target)
        if url is None:
            self.logger.warning('Link removed because it runs code or opens a local file: {name}',
                                slide_num=self.slide_number, name=target[:60])
            return None
        return {'url': url}

    # === 도형 추출 (기존 로직 + Phase 2 개선사항) ===

    def extract_shape_position(self, sp_pr) -> Dict:
        """도형 위치 및 크기 추출"""
        position = {'x': 0, 'y': 0, 'width': 0, 'height': 0, 'rotation': 0}

        if sp_pr is None:
            return position

        xfrm = None
        # sp_pr may already be an a:xfrm element (e.g., tables within graphicFrame)
        tag = sp_pr.tag if hasattr(sp_pr, 'tag') else None
        if tag and self._strip_namespace(tag) in ('xfrm', 'txXfrm'):
            xfrm = sp_pr
        else:
            xfrm = sp_pr.find('.//a:xfrm', self.ns)

        if xfrm is not None:
            off = xfrm.find('a:off', self.ns)
            if off is not None:
                position['x'] = self.emu_to_layout_px(int(off.get('x', 0)))
                position['y'] = self.emu_to_layout_px(int(off.get('y', 0)))

            ext = xfrm.find('a:ext', self.ns)
            if ext is not None:
                position['width'] = self.emu_to_layout_px(int(ext.get('cx', 0)))
                position['height'] = self.emu_to_layout_px(int(ext.get('cy', 0)))

            rot = xfrm.get('rot')
            if rot:
                position['rotation'] = int(rot) / 60000

            position['flip_h'] = xfrm.get('flipH') in ('1', 'true')
            position['flip_v'] = xfrm.get('flipV') in ('1', 'true')

        # 선처럼 폭/높이가 0인 도형도 중심이 피벗이어야 한다
        position['pivot_x'] = position['x'] + position['width'] / 2.0
        position['pivot_y'] = position['y'] + position['height'] / 2.0

        return position

    UNSUPPORTED_FILLS = {
        'a:pattFill': 'Pattern fills are not supported, so a shape may have the wrong colour',
        'a:grpFill': 'Fills shared by a group are not supported, so a shape may have the wrong colour'
    }

    def extract_shape_fill(self, sp_pr, style_elem=None) -> Dict:
        """도형 채우기 추출 (명시적 채우기가 없으면 p:style/a:fillRef 상속)"""
        fill = {
            'type': 'none',
            'color': '#FFFFFF',
            'gradient': None,
            'gradient_angle': 0,
            'gradient_type': 'linear'
        }

        if sp_pr is None:
            return fill

        solid = sp_pr.find('a:solidFill', self.ns)
        if solid is not None:
            fill['type'] = 'solid'
            fill['color'] = self.color_to_hex(solid)
            return fill

        blip_fill = sp_pr.find('a:blipFill', self.ns)
        if blip_fill is not None:
            blip = blip_fill.find('a:blip', self.ns)
            if blip is not None:
                rel_id = self._blip_embed_id(blip)
                return {
                    'type': 'image',
                    'rel_id': rel_id,
                    'crop': self._extract_source_crop(blip_fill),
                    'stretch': blip_fill.find('a:stretch', self.ns) is not None
                }

        grad = sp_pr.find('a:gradFill', self.ns)
        if grad is not None:
            return self._parse_gradient(grad, self.theme_colors)

        no_fill = sp_pr.find('a:noFill', self.ns)
        if no_fill is not None:
            fill['type'] = 'none'
            return fill

        for tag, reason in self.UNSUPPORTED_FILLS.items():
            if sp_pr.find(tag, self.ns) is not None:
                self.logger.warning(reason, slide_num=self.slide_number)

        fill_ref = style_elem.find('a:fillRef', self.ns) if style_elem is not None else None
        if fill_ref is not None and (fill_ref.get('idx') or '0') != '0':
            resolved = self._resolve_color(fill_ref, self.theme_colors)
            if resolved:
                fill['type'] = 'solid'
                fill['color'] = resolved

        return fill

    def _parse_gradient(self, grad: ET.Element, colors: Dict[str, str]) -> Dict:
        """a:gradFill을 정렬된 색 정지점과 방향으로 변환"""
        stops = []
        for gs in grad.findall('a:gsLst/a:gs', self.ns):
            color = self._resolve_color(gs, colors) or '#000000'
            stops.append((float(gs.get('pos', 0)) / 100000, color))
        lin = grad.find('a:lin', self.ns)
        path = grad.find('a:path', self.ns)
        try:
            angle = int(lin.get('ang', 0)) / 60000 if lin is not None else 0
        except ValueError:
            angle = 0
        return {
            'type': 'gradient',
            'color': stops[0][1] if stops else '#FFFFFF',
            'gradient': sorted(stops, key=lambda stop: stop[0]),
            'gradient_angle': angle,
            'gradient_type': path.get('path', 'path') if path is not None else 'linear'
        }

    def extract_shape_border(self, sp_pr, style_elem=None) -> Dict:
        """도형 테두리 추출 (명시적 a:ln 이 없으면 p:style/a:lnRef 상속)"""
        border = {'width': 0, 'color': '#000000', 'style': 'solid'}

        if sp_pr is None:
            return border

        ln = sp_pr.find('.//a:ln', self.ns)
        if ln is not None and ln.find('a:noFill', self.ns) is not None:
            return border

        explicit_color = False
        if ln is not None:
            w = ln.get('w')
            if w:
                border['width'] = self.emu_to_layout_px(int(w))

            solid = ln.find('a:solidFill', self.ns)
            if solid is not None:
                # 굵기를 생략한 선은 9525 EMU(1px)다
                border['width'] = border['width'] or self.emu_to_layout_px(9525)
                border['color'] = self.color_to_hex(solid)
                explicit_color = True

            dash = ln.find('.//a:prstDash', self.ns)
            if dash is not None:
                border['style'] = self._dash_to_css(dash.get('val', 'solid'))

        ln_ref = style_elem.find('a:lnRef', self.ns) if style_elem is not None else None
        if ln_ref is not None:
            if not border['width'] or (ln is not None and not ln.get('w')):
                border['width'] = self._theme_line_width(ln_ref.get('idx'))
            if not explicit_color:
                resolved = self._resolve_color(ln_ref, self.theme_colors)
                if resolved:
                    border['color'] = resolved

        return border

    def _theme_line_width(self, idx: Optional[str]) -> float:
        """lnRef idx(1기반)에 해당하는 테마 선 굵기"""
        try:
            position = int(idx or 0)
        except ValueError:
            return 0.0
        if 1 <= position <= len(self.theme_line_widths):
            return self.theme_line_widths[position - 1]
        return 0.0

    @staticmethod
    def _dash_to_css(dash_val: str) -> str:
        """prstDash 값을 CSS border-style로 변환"""
        if dash_val in ('dot', 'sysDot'):
            return 'dotted'
        if dash_val == 'solid' or not dash_val:
            return 'solid'
        return 'dashed'

    ARROW_SIZES = {'sm': 2.0, 'med': 3.0, 'lg': 4.0}

    def _diagram_text_transform(self, shape, sp_pr) -> Optional[Dict]:
        """SmartArt는 dsp:txXfrm 으로 본문을 따로 배치한다 (회전은 도형 기준 상대값)"""
        tx_xfrm = shape.find('dsp:txXfrm', self.ns)
        shape_xfrm = sp_pr.find('a:xfrm', self.ns) if sp_pr is not None else None
        if tx_xfrm is None or shape_xfrm is None:
            return None

        try:
            rotation = int(tx_xfrm.get('rot', 0)) / 60000
        except ValueError:
            return None

        text_ext = tx_xfrm.find('a:ext', self.ns)
        shape_ext = shape_xfrm.find('a:ext', self.ns)
        if text_ext is None or shape_ext is None:
            return None

        try:
            shape_cx = int(shape_ext.get('cx', 0))
            shape_cy = int(shape_ext.get('cy', 0))
            text_cx = int(text_ext.get('cx', 0))
            text_cy = int(text_ext.get('cy', 0))
        except ValueError:
            return None
        if not shape_cx or not shape_cy:
            return None

        offset_x = offset_y = 0.0
        if not rotation:
            if shape_xfrm.get('rot', '0') != '0':
                return None
            text_position = self.extract_shape_position(tx_xfrm)
            shape_position = self.extract_shape_position(shape_xfrm)
            offset_x = (text_position['pivot_x'] - shape_position['pivot_x']) / shape_position['width']
            offset_y = (text_position['pivot_y'] - shape_position['pivot_y']) / shape_position['height']

        # 그룹 변환으로 크기가 바뀌어도 따라가도록 비율로 보관한다
        return {
            'rotation': rotation,
            'offset_x': offset_x,
            'offset_y': offset_y,
            'width_ratio': text_cx / shape_cx,
            'height_ratio': text_cy / shape_cy,
        }

    def _extract_connector(self, sp_pr) -> Dict:
        """연결선 지오메트리와 화살표 끝 모양 추출"""
        connector = {'preset': 'line', 'adjust': {}, 'head': None, 'tail': None}

        if sp_pr is None:
            return connector

        prst_geom = sp_pr.find('a:prstGeom', self.ns)
        if prst_geom is not None:
            connector['preset'] = prst_geom.get('prst', 'line')
            for gd in prst_geom.findall('a:avLst/a:gd', self.ns):
                fmla = gd.get('fmla', '')
                if gd.get('name') and fmla.startswith('val '):
                    try:
                        connector['adjust'][gd.get('name')] = float(fmla[4:])
                    except ValueError:
                        continue

        ln = sp_pr.find('a:ln', self.ns)
        if ln is not None:
            for key, tag in (('head', 'a:headEnd'), ('tail', 'a:tailEnd')):
                end = ln.find(tag, self.ns)
                if end is not None and end.get('type', 'none') != 'none':
                    connector[key] = {
                        'width': self.ARROW_SIZES.get(end.get('w', 'med'), 3.0),
                        'length': self.ARROW_SIZES.get(end.get('len', 'med'), 3.0)
                    }

        return connector

    def _connector_path(self, preset: str, adjust: Dict[str, float],
                        origin: float, width: float, height: float) -> str:
        """연결선 프리셋을 SVG 경로로 변환 (좌표는 실제 픽셀)"""
        x1, y1 = origin, origin
        x2, y2 = origin + width, origin + height

        if preset == 'bentConnector2':
            return f"M {x1:.2f} {y1:.2f} L {x2:.2f} {y1:.2f} L {x2:.2f} {y2:.2f}"

        if preset == 'bentConnector3':
            # adj1은 100000 = 폭 100%, 100%를 넘으면 연결선이 도형 밖으로 꺾인다
            mid = x1 + width * adjust.get('adj1', 50000.0) / 100000.0
            return (
                f"M {x1:.2f} {y1:.2f} L {mid:.2f} {y1:.2f} "
                f"L {mid:.2f} {y2:.2f} L {x2:.2f} {y2:.2f}"
            )

        return f"M {x1:.2f} {y1:.2f} L {x2:.2f} {y2:.2f}"

    def _build_connector_svg(self, element: Dict) -> str:
        """연결선을 화살표 포함 SVG로 렌더링"""
        connector = element['connector']
        pos = element.get('position', {})
        border = element.get('border', {})

        width = max(self._safe_dimension(pos.get('width')), 0.0)
        height = max(self._safe_dimension(pos.get('height')), 0.0)
        stroke_width = border.get('width') or 1.0
        stroke = border.get('color', '#000000')

        # 화살표와 꺾임이 도형 밖으로 나가므로 여백을 둔 캔버스를 쓴다
        pad = max(stroke_width * 6.0, 12.0)
        path = self._connector_path(
            connector.get('preset', 'line'), connector.get('adjust', {}), pad, width, height
        )

        dash = ''
        style = border.get('style', 'solid')
        if style == 'dotted':
            dash = f' stroke-dasharray="{stroke_width:.2f} {stroke_width * 2:.2f}"'
        elif style == 'dashed':
            dash = f' stroke-dasharray="{stroke_width * 4:.2f} {stroke_width * 3:.2f}"'

        # SVG id는 문서 전체에서 하나여야 하므로 슬라이드 번호를 붙인다
        marker_id_base = f"arrow{self.slide_number}-{element.get('z_index', 0)}"
        defs = []
        markers = ''
        for key, attr in (('head', 'marker-start'), ('tail', 'marker-end')):
            end = connector.get(key)
            if not end:
                continue
            marker_id = f"{marker_id_base}{key}"
            defs.append(
                f'<marker id="{marker_id}" viewBox="0 0 10 10" refX="9" refY="5" '
                f'markerWidth="{end["length"]:.1f}" markerHeight="{end["width"]:.1f}" '
                f'orient="auto-start-reverse" markerUnits="strokeWidth">'
                f'<path d="M 0 0 L 10 5 L 0 10 z" fill="{stroke}" /></marker>'
            )
            markers += f' {attr}="url(#{marker_id})"'

        defs_markup = f'<defs>{"".join(defs)}</defs>' if defs else ''

        return (
            f'<svg viewBox="0 0 {width + pad * 2:.2f} {height + pad * 2:.2f}" '
            'xmlns="http://www.w3.org/2000/svg" '
            f'style="position: absolute; left: {-pad:.2f}px; top: {-pad:.2f}px; '
            f'width: {width + pad * 2:.2f}px; height: {height + pad * 2:.2f}px; '
            'overflow: visible; pointer-events: none;">'
            f'{defs_markup}'
            f'<path d="{path}" fill="none" stroke="{stroke}" '
            f'stroke-width="{stroke_width:.2f}"{dash}{markers} /></svg>'
        )

    # === 텍스트 추출 (하이퍼링크 포함) ===

    @staticmethod
    def _strip_namespace(tag: str) -> str:
        """네임스페이스 제거"""
        return tag.split('}')[-1] if '}' in tag else tag

    def _hpt_to_px(self, value: int) -> float:
        """1/100 포인트 값을 픽셀로 변환"""
        points = value / 100.0
        return points * (self.layout_dpi / 72.0)

    def _pt_to_px(self, value: float) -> float:
        """포인트 값을 픽셀로 변환"""
        return float(value) * (self.layout_dpi / 72.0)

    def _default_indent_px(self, level: int) -> float:
        """레벨 기반 기본 들여쓰기"""
        base_emu = 457200  # 0.5 inch
        return self.emu_to_layout_px(base_emu * max(level, 0))

    def _parse_line_spacing(self, ln_spc_elem) -> Optional[Dict]:
        """줄 간격 파싱"""
        if ln_spc_elem is None:
            return None

        spc_pct = ln_spc_elem.find('a:spcPct', self.ns)
        if spc_pct is not None and spc_pct.get('val'):
            try:
                # PowerPoint의 배수 행간은 "단일 행간(≈1.2em)"에 대한 비율
                value = int(spc_pct.get('val')) / 100000 * 1.2
                return {'value': value, 'unit': 'multiple'}
            except ValueError:
                return None

        spc_pts = ln_spc_elem.find('a:spcPts', self.ns)
        if spc_pts is not None and spc_pts.get('val'):
            try:
                value_px = self._hpt_to_px(int(spc_pts.get('val')))
                return {'value': value_px, 'unit': 'px'}
            except ValueError:
                return None

        return None

    def _parse_spacing(self, spc_elem) -> float:
        """문단 앞/뒤 간격 파싱 (픽셀 반환)"""
        if spc_elem is None:
            return 0.0

        spc_pts = spc_elem.find('a:spcPts', self.ns)
        if spc_pts is not None and spc_pts.get('val'):
            try:
                return self._hpt_to_px(int(spc_pts.get('val')))
            except ValueError:
                return 0.0

        return 0.0

    def _parse_spacing_percent(self, spc_elem) -> Optional[float]:
        """비율 기반 문단 간격 (문단 글자 크기 기준이므로 런 파싱 후 해석)"""
        if spc_elem is None:
            return None

        spc_pct = spc_elem.find('a:spcPct', self.ns)
        if spc_pct is not None and spc_pct.get('val'):
            try:
                return int(spc_pct.get('val')) / 100000
            except ValueError:
                return None

        return None

    def _parse_paragraph_properties(self, p_pr, level_hint: int) -> Dict:
        """문단 속성 파싱"""
        alignment = 'left'
        level = level_hint
        list_type = None
        bullet_char = None
        bullet_font = None
        numbering = None

        margin_left = None
        margin_right = None
        text_indent = 0.0

        space_before = 0.0
        space_after = 0.0
        space_before_pct = None
        space_after_pct = None
        line_spacing = None

        bullet_size_pct = None
        bullet_size_pts = None
        bullet_color = None

        if p_pr is not None:
            align = p_pr.get('algn')
            if align == 'ctr':
                alignment = 'center'
            elif align == 'r':
                alignment = 'right'
            elif align == 'just':
                alignment = 'justify'

            if p_pr.get('lvl') is not None:
                try:
                    level = int(p_pr.get('lvl'))
                except ValueError:
                    level = level_hint

            bu_none = p_pr.find('a:buNone', self.ns)
            if bu_none is None:
                bu_auto = p_pr.find('a:buAutoNum', self.ns)
                bu_char = p_pr.find('a:buChar', self.ns)

                if p_pr.find('a:buBlip', self.ns) is not None:
                    list_type, bullet_char = 'bullet', '•'
                if bu_auto is not None:
                    list_type = 'number'
                    numbering = {
                        'type': bu_auto.get('type', 'arabicPeriod'),
                        'start_at': int(bu_auto.get('startAt', 1)),
                        'level': level
                    }
                elif bu_char is not None:
                    list_type = 'bullet'
                    bullet_char = bu_char.get('char', '•')
                    bu_font = p_pr.find('a:buFont', self.ns)
                    if bu_font is not None:
                        bullet_font = bu_font.get('typeface')
                    bullet_char, bullet_font = readable_bullet(bullet_char, bullet_font)

                bu_sz_pct = p_pr.find('a:buSzPct', self.ns)
                if bu_sz_pct is not None and bu_sz_pct.get('val'):
                    try:
                        bullet_size_pct = int(bu_sz_pct.get('val')) / 100000
                    except ValueError:
                        bullet_size_pct = None

                bu_sz_pts = p_pr.find('a:buSzPts', self.ns)
                if bu_sz_pts is not None and bu_sz_pts.get('val'):
                    try:
                        bullet_size_pts = int(bu_sz_pts.get('val')) / 100
                    except ValueError:
                        bullet_size_pts = None

                bu_clr = p_pr.find('a:buClr', self.ns)
                if bu_clr is not None:
                    bullet_color = self.color_to_hex(bu_clr)

            mar_l = p_pr.get('marL')
            if mar_l is not None:
                try:
                    margin_left = self.emu_to_layout_px(int(mar_l))
                except ValueError:
                    margin_left = None

            mar_r = p_pr.get('marR')
            if mar_r is not None:
                try:
                    margin_right = self.emu_to_layout_px(int(mar_r))
                except ValueError:
                    margin_right = None

            indent = p_pr.get('indent')
            if indent is not None:
                try:
                    text_indent = self.emu_to_layout_px(int(indent))
                except ValueError:
                    text_indent = 0.0

            space_before = self._parse_spacing(p_pr.find('a:spcBef', self.ns))
            space_after = self._parse_spacing(p_pr.find('a:spcAft', self.ns))
            space_before_pct = self._parse_spacing_percent(p_pr.find('a:spcBef', self.ns))
            space_after_pct = self._parse_spacing_percent(p_pr.find('a:spcAft', self.ns))
            line_spacing = self._parse_line_spacing(p_pr.find('a:lnSpc', self.ns))

        if margin_left is None:
            margin_left = self._default_indent_px(level)

        return {
            'alignment': alignment,
            'level': level,
            'list_type': list_type,
            'bullet_char': bullet_char,
            'bullet_font': bullet_font,
            'bullet_size_pct': bullet_size_pct,
            'bullet_size_pts': bullet_size_pts,
            'bullet_color': bullet_color,
            'numbering': numbering,
            'margin_left': margin_left,
            'margin_right': margin_right or 0.0,
            'text_indent': text_indent,
            'space_before': space_before,
            'space_after': space_after,
            'space_before_pct': space_before_pct,
            'space_after_pct': space_after_pct,
            'default_run': self._parse_run_properties(p_pr.find('a:defRPr', self.ns)) if p_pr is not None else {},
            'line_spacing': line_spacing
        }

    def _parse_run_properties(self, r_pr) -> Dict:
        """rPr/defRPr에서 명시적으로 지정된 서식만 추출"""
        props: Dict = {}
        if r_pr is None:
            return props

        latin = r_pr.find('a:latin', self.ns)
        if latin is not None and latin.get('typeface'):
            props['font_family'] = self._resolve_typeface(latin.get('typeface'))
        # 동아시아 글꼴은 라틴 글꼴을 대체하지 않고 한글/한자에만 쓰인다
        east_asian = r_pr.find('a:ea', self.ns)
        if east_asian is not None and not (east_asian.get('typeface') or '+').startswith('+'):
            props['east_asian_font'] = east_asian.get('typeface')

        sz = r_pr.get('sz')
        if sz:
            try:
                props['font_size'] = int(sz) / 100
            except ValueError:
                pass

        solid = r_pr.find('a:solidFill', self.ns)
        if solid is not None:
            props['color'] = self.color_to_hex(solid)

        if r_pr.get('b') is not None:
            props['bold'] = r_pr.get('b') in ('1', 'true')
        if r_pr.get('i') is not None:
            props['italic'] = r_pr.get('i') in ('1', 'true')
        if r_pr.get('u') is not None:
            props['underline'] = r_pr.get('u') != 'none'
        if r_pr.get('strike') is not None:
            props['strike'] = r_pr.get('strike') != 'noStrike'
        try:
            if r_pr.get('baseline') is not None:
                props['baseline'] = int(r_pr.get('baseline')) / 1000
            if r_pr.get('spc') is not None:
                props['letter_spacing'] = self._hpt_to_px(int(r_pr.get('spc')))
        except ValueError:
            pass
        if r_pr.get('cap') is not None:
            props['caps'] = r_pr.get('cap')

        return props

    def _parse_text_run(self, run_elem, zip_ref=None, slide_rels_path=None,
                        paragraph_defaults: Optional[Dict] = None,
                        link_color: Optional[str] = None) -> Optional[Dict]:
        """텍스트 런 파싱"""
        t = run_elem.find('a:t', self.ns)
        if t is None or t.text is None:
            # 빈 런이라도 강제 개행 처리 가능
            if run_elem.findall('.//a:br', self.ns):
                return {'text': '<br/>', 'is_break': True}
            return None

        text = t.text
        r_pr = run_elem.find('a:rPr', self.ns)

        default_text_color = self.theme_colors.get('tx1', '#000000')

        formatting = {
            'font_family': None,
            'font_size': 18,
            'color': default_text_color,
            'bold': False,
            'italic': False,
            'underline': False
        }
        formatting.update(paragraph_defaults or {})
        own = self._parse_run_properties(r_pr)
        formatting.update(own)
        formatting['explicit'] = formatting.get('explicit', set()) | set(own)

        if r_pr is not None and r_pr.get('lang'):
            self.languages[r_pr.get('lang')] += len(text)

        hyperlink = self._resolve_link(
            r_pr.find('a:hlinkClick', self.ns) if r_pr is not None else None, zip_ref, slide_rels_path)
        if hyperlink and 'color' not in own:
            formatting['color'] = link_color or self.theme_colors['hlink']
            formatting['explicit'].add('color')

        return {
            'text': text,
            'formatting': formatting,
            'hyperlink': hyperlink,
            'is_break': False
        }

    def _build_gradient_css(self, fill: Dict) -> str:
        """그라디언트 CSS 생성"""
        stops = fill.get('gradient') or []
        if not stops:
            return 'transparent'

        stop_css = ', '.join([f"{color} {pos * 100:.2f}%" for pos, color in stops])
        if fill.get('gradient_type', 'linear') != 'linear':
            return f"radial-gradient(circle, {stop_css})"

        # DrawingML의 0도는 왼쪽→오른쪽, CSS의 0deg는 아래→위
        return f"linear-gradient({(fill.get('gradient_angle', 0) + 90) % 360:.2f}deg, {stop_css})"

    def _build_background_style(self, bg: Dict) -> str:
        """슬라이드 배경 CSS 문자열 생성"""
        if bg.get('type') == 'gradient' and bg.get('gradient'):
            return f"background: {self._build_gradient_css(bg)};"
        style = f"background-color: {bg.get('color') or '#FFFFFF'};"
        if bg.get('type') == 'image':
            size = 'auto' if bg.get('tile') else '100% 100%'
            style += f" background-image: url('{file_url(bg['path'])}'); background-size: {size};"
            if bg.get('tint'):
                style += f" background-color: {bg['tint']}; background-blend-mode: multiply;"
        return style

    def _to_roman(self, number: int, uppercase: bool = True) -> str:
        """정수를 로마 숫자로 변환"""
        numeral_map = (
            (1000, 'M'), (900, 'CM'), (500, 'D'), (400, 'CD'),
            (100, 'C'), (90, 'XC'), (50, 'L'), (40, 'XL'),
            (10, 'X'), (9, 'IX'), (5, 'V'), (4, 'IV'), (1, 'I')
        )
        result = []
        n = max(1, number)
        for value, numeral in numeral_map:
            while n >= value:
                result.append(numeral)
                n -= value
        roman = ''.join(result)
        return roman if uppercase else roman.lower()

    def _to_alpha(self, number: int, uppercase: bool = True) -> str:
        """정수를 알파벳 시퀀스로 변환 (1 → A)"""
        n = max(1, number)
        chars = []
        while n > 0:
            n, remainder = divmod(n - 1, 26)
            chars.append(chr(ord('A') + remainder))
        alpha = ''.join(reversed(chars))
        return alpha if uppercase else alpha.lower()

    def _format_number_bullet(self, number: int, num_type: str) -> str:
        """자동 번호 스타일을 텍스트로 변환"""
        num_type = num_type or 'arabicPeriod'
        mapping = {
            'arabicPeriod': f"{number}.",
            'arabicParenR': f"{number})",
            'romanUpperPeriod': f"{self._to_roman(number)}.",
            'romanLowerPeriod': f"{self._to_roman(number, uppercase=False)}.",
            'alphaUpperPeriod': f"{self._to_alpha(number)}.",
            'alphaLowerPeriod': f"{self._to_alpha(number, uppercase=False)}.",
            'alphaLowerParenR': f"{self._to_alpha(number, uppercase=False)})",
            'alphaUpperParenR': f"{self._to_alpha(number)})"
        }

        return mapping.get(num_type, f"{number}.")

    @staticmethod
    def _safe_dimension(value: Optional[float]) -> float:
        """치수 값 안전 반환"""
        if value is None:
            return 0.0
        return float(value)

    def _apply_single_transform(self, position: Dict, transform: Dict) -> Dict:
        """단일 그룹 변환을 위치에 적용"""
        pos = {
            'x': self._safe_dimension(position.get('x')),
            'y': self._safe_dimension(position.get('y')),
            'width': self._safe_dimension(position.get('width')),
            'height': self._safe_dimension(position.get('height')),
            'rotation': position.get('rotation', 0.0),
            'pivot_x': position.get('pivot_x'),
            'pivot_y': position.get('pivot_y')
        }

        offset_x = transform.get('offset_x', 0.0)
        offset_y = transform.get('offset_y', 0.0)
        origin_x = transform.get('origin_x', 0.0)
        origin_y = transform.get('origin_y', 0.0)
        scale_x = transform.get('scale_x', 1.0)
        scale_y = transform.get('scale_y', 1.0)
        rotation = transform.get('rotation', 0.0)
        transform_pivot_x = transform.get('pivot_x', offset_x + pos['width'] / 2.0)
        transform_pivot_y = transform.get('pivot_y', offset_y + pos['height'] / 2.0)

        pos['x'] = offset_x + (pos['x'] - origin_x) * scale_x
        pos['y'] = offset_y + (pos['y'] - origin_y) * scale_y
        pos['width'] *= scale_x
        pos['height'] *= scale_y

        pivot_x = position.get('pivot_x')
        pivot_y = position.get('pivot_y')
        if pivot_x is None:
            pivot_x = position.get('x', 0.0) + position.get('width', 0.0) / 2.0
        if pivot_y is None:
            pivot_y = position.get('y', 0.0) + position.get('height', 0.0) / 2.0

        pivot_x = offset_x + (pivot_x - origin_x) * scale_x
        pivot_y = offset_y + (pivot_y - origin_y) * scale_y

        if rotation:
            theta = math.radians(rotation)
            dx = pos['x'] - transform_pivot_x
            dy = pos['y'] - transform_pivot_y
            rotated_x = transform_pivot_x + dx * math.cos(theta) - dy * math.sin(theta)
            rotated_y = transform_pivot_y + dx * math.sin(theta) + dy * math.cos(theta)
            pos['x'] = rotated_x
            pos['y'] = rotated_y

            dx_p = pivot_x - transform_pivot_x
            dy_p = pivot_y - transform_pivot_y
            pivot_x = transform_pivot_x + dx_p * math.cos(theta) - dy_p * math.sin(theta)
            pivot_y = transform_pivot_y + dx_p * math.sin(theta) + dy_p * math.cos(theta)

        pos['rotation'] = pos.get('rotation', 0.0) + rotation
        pos['pivot_x'] = pivot_x
        pos['pivot_y'] = pivot_y
        pos['flip_h'] = position.get('flip_h', False)
        pos['flip_v'] = position.get('flip_v', False)

        return pos

    def _apply_transform_chain(self, position: Dict, transform_chain: List[Dict]) -> Dict:
        """여러 그룹 변환을 순차적으로 적용"""
        adjusted = self._ensure_position_defaults(dict(position))
        for transform in reversed(transform_chain):
            adjusted = self._apply_single_transform(adjusted, transform)
        adjusted = self._ensure_position_defaults(adjusted)
        adjusted = self._align_position_to_pivot(adjusted)
        return adjusted

    def _render_paragraphs(self, paragraphs: List[Dict], wrap_text: bool = True) -> str:
        """문단 리스트를 HTML 문자열로 변환"""
        html_parts: List[str] = []
        number_counters: Dict[int, int] = {}

        for para in paragraphs:
            runs = para.get('runs', [])
            if not runs and not para.get('is_empty'):
                continue

            if para.get('is_empty'):
                spacer_styles = [
                    f"margin-top: {para.get('space_before', 0.0):.2f}px",
                    f"margin-bottom: {para.get('space_after', 0.0):.2f}px",
                    f"font-size: {para.get('empty_font_size', 18)}pt"
                ]
                html_parts.append(
                    f'<p class="ppt-paragraph" style="{"; ".join(spacer_styles)}"><br></p>'
                )
                continue

            bullet_text = None
            bullet_font = para.get('bullet_font')

            if para.get('list_type') == 'number' and para.get('numbering'):
                numbering = para['numbering']
                level = numbering.get('level', 0)
                for deeper in list(number_counters.keys()):
                    if deeper > level:
                        number_counters.pop(deeper, None)

                start_at = numbering.get('start_at', 1)
                current = number_counters.get(level, start_at - 1) + 1
                number_counters[level] = current
                bullet_text = self._format_number_bullet(current, numbering.get('type'))
            elif para.get('list_type') == 'bullet':
                bullet_text = para.get('bullet_char') or '•'

            para_styles = [
                f"text-align: {para.get('alignment', 'left')}",
                f"margin-top: {para.get('space_before', 0.0):.2f}px",
                f"margin-bottom: {para.get('space_after', 0.0):.2f}px"
            ]

            margin_left = para.get('margin_left', 0.0)
            margin_right = para.get('margin_right', 0.0)
            text_indent = para.get('text_indent', 0.0)

            # marL + 음수 indent = 글머리 위치, marL = 본문 시작 위치
            hanging_indent = bullet_text is not None and text_indent < 0

            para_styles.append(f"margin-left: {(margin_left + text_indent) if hanging_indent else margin_left:.2f}px")
            para_styles.append(f"margin-right: {margin_right:.2f}px")

            if text_indent and not hanging_indent:
                para_styles.append(f"text-indent: {text_indent:.2f}px")

            line_spacing = para.get('line_spacing')
            if line_spacing:
                if line_spacing.get('unit') == 'multiple':
                    para_styles.append(f"line-height: {line_spacing['value']:.3f}")
                else:
                    para_styles.append(f"line-height: {line_spacing['value']:.2f}px")

            if bullet_text is not None:
                para_styles.extend([
                    "display: flex",
                    "align-items: baseline"
                ])
                if not hanging_indent:
                    para_styles.append("gap: 8px")
                if not wrap_text:
                    para_styles.append("white-space: nowrap")
            else:
                para_styles.append("white-space: pre-wrap" if wrap_text else "white-space: nowrap")

            run_fragments: List[str] = []
            for run in runs:
                if run.get('is_break'):
                    run_fragments.append('<br>')
                    continue

                fmt = run.get('formatting', {})
                span_styles = [
                    f"font-family: {self._font_stack(fmt.get('font_family'), fmt.get('east_asian_font'))}",
                    f"font-size: {round(fmt.get('font_size', 18), 2):g}pt",
                    f"color: {fmt.get('color', '#000000')}"
                ]
                if fmt.get('bold'):
                    span_styles.append("font-weight: bold")
                if fmt.get('italic'):
                    span_styles.append("font-style: italic")
                decorations = [css for key, css in (('underline', 'underline'), ('strike', 'line-through'))
                               if fmt.get(key)]
                if decorations:
                    span_styles.append(f"text-decoration: {' '.join(decorations)}")
                if fmt.get('baseline'):
                    span_styles.append(f"vertical-align: {fmt['baseline']:g}%")
                    span_styles[1] = f"font-size: {round(fmt.get('font_size', 18) * 0.65, 2):g}pt"
                if fmt.get('letter_spacing'):
                    span_styles.append(f"letter-spacing: {fmt['letter_spacing']:.2f}px")
                if fmt.get('caps') in ('all', 'small'):
                    span_styles.append(
                        "text-transform: uppercase" if fmt['caps'] == 'all' else "font-variant-caps: small-caps")

                sanitized = self._escape_html(run.get('text', ''))
                sanitized = sanitized.replace('\n', '<br>')

                content_html = f'<span style="{"; ".join(span_styles)}">{sanitized}</span>'
                if run.get('hyperlink'):
                    content_html = (
                        f'<a {anchor_attributes(run["hyperlink"])} '
                        f'style="text-decoration: underline; color: {fmt.get("color", "#1a0dab")}">'
                        f'{content_html}</a>'
                    )

                run_fragments.append(content_html)

            if not run_fragments and bullet_text is None:
                continue

            if bullet_text is not None:
                first_fmt = next((run.get('formatting', {}) for run in runs if not run.get('is_break')), {})
                try:
                    base_pt = float(first_fmt.get('font_size', 18) or 18)
                except (TypeError, ValueError):
                    base_pt = 18.0

                if para.get('bullet_size_pts'):
                    bullet_pt = para['bullet_size_pts']
                elif para.get('bullet_size_pct'):
                    bullet_pt = base_pt * para['bullet_size_pct']
                else:
                    bullet_pt = base_pt

                bullet_styles = [
                    "flex: 0 0 auto",
                    f"font-size: {bullet_pt:.1f}pt",
                    f"color: {para.get('bullet_color') or first_fmt.get('color', '#000000')}"
                ]
                if hanging_indent:
                    bullet_styles.append(f"width: {-text_indent:.2f}px")
                else:
                    bullet_styles.append("min-width: 24px")
                if bullet_font:
                    bullet_styles.append(f"font-family: {self._font_stack(bullet_font)}")
                bullet_html = f'<span class="ppt-bullet" style="{"; ".join(bullet_styles)}">{self._escape_html(bullet_text)}</span>'
                text_container = (
                    f'<span class="ppt-run-container" '
                    f'style="flex: 1 1 auto; white-space: {"pre-wrap" if wrap_text else "nowrap"}; '
                    f'overflow: visible; min-width: 0;">'
                    f'{"".join(run_fragments)}</span>'
                )
                html_parts.append(
                    f'<p class="ppt-paragraph" style="{"; ".join(para_styles)}">'
                    f'{bullet_html}{text_container}</p>'
                )
            else:
                html_parts.append(
                    f'<p class="ppt-paragraph" style="{"; ".join(para_styles)}">'
                    f'{"".join(run_fragments)}</p>'
                )

        return ''.join(html_parts)

    def _build_chart_element(self, element: Dict) -> str:
        """Chart.js 요소 HTML 생성. 캔버스 안의 표는 화면 낭독기와 스크립트 실패 때 쓰인다."""
        config = element['chart_config']
        language = self._deck_language()
        title = chart_name(config, language)
        table = chart_table(config, language)

        def row(cells, tag):
            values = ('' if cell is None else show_number(cell, None) if isinstance(cell, float) else str(cell) for cell in cells)
            return f"<tr>{''.join(f'<{tag}>{html.escape(value)}</{tag}>' for value in values)}</tr>"

        caption = ''.join(f'<span>{html.escape(line)}</span>' for line in [title] + axis_titles(config, language))
        config_attr = html.escape(json.dumps(config, ensure_ascii=False), quote=True)
        return (
            f'<div class="ppt-element chart-element{" ppt-animated" if element.get("animation") else ""}" data-shape-id="{html.escape(element.get("shape_id") or "", quote=True)}" '
            f'style="{"; ".join(self._box_styles(element))}">'
            f'<canvas id="{element["chart_id"]}" role="img" aria-label="{html.escape(title, quote=True)}" '
            f'data-chart-config="{config_attr}">'
            f'<table class="chart-data"><caption>{caption}</caption>'
            f'<thead>{row(table["header"], "th")}</thead>'
            f'<tbody>{"".join(row(cells, "td") for cells in table["rows"])}</tbody></table>'
            f'</canvas></div>'
        )

    @staticmethod
    def _box_styles(element: Dict) -> List[str]:
        """모든 요소가 공유하는 위치, 크기, 겹침 순서와 나타내기 효과"""
        pos = element['position']
        styles = [
            f"left: {pos.get('x', 0.0):.2f}px",
            f"top: {pos.get('y', 0.0):.2f}px",
            f"width: {pos.get('width', 0.0):.2f}px",
            f"height: {pos.get('height', 0.0):.2f}px",
            f"z-index: {element.get('z_index', 1)}"
        ]
        if element.get('animation'):
            styles.extend(animation_css(element['animation']))
        return styles

    def _inherited_paragraph(self, p_pr: Optional[ET.Element], list_styles: List[ET.Element]) -> Dict:
        """상속 층을 우선순위대로 모두 겹친 문단 속성"""
        try:
            level = int(p_pr.get('lvl', 0)) if p_pr is not None else 0
        except ValueError:
            level = 0
        layers = level_layers(list_styles, level) + [p_pr]
        paragraph = self._parse_paragraph_properties(merge_layers('pPr', layers), level_hint=level)

        # 표 스타일은 프레젠테이션 기본값보다 강하고 나머지 층보다 약하다. 나머지 층이 정한 속성을 적어 둔다
        deck_defaults = level_layers([self.placeholders.default_text_style], level)
        stronger = merge_layers('pPr', layers[len(deck_defaults):])
        paragraph['default_run']['explicit'] = set(self._parse_run_properties(stronger.find('a:defRPr', self.ns)))
        return paragraph

    def extract_text_with_formatting(self, shape, zip_ref=None, slide_rels_path=None) -> Tuple[List[Dict], str, Dict[str, float], Dict[str, object]]:
        """텍스트 및 서식 추출 (하이퍼링크 포함)"""
        paragraphs = []

        body_pr = merge_layers('bodyPr', self.placeholders.body_properties(shape))
        list_styles = self.placeholders.list_styles(shape)
        font_scale, spacing_scale = autofit_scale(body_pr)
        anchor = 't'
        padding = {side: self.emu_to_layout_px(emu) for side, emu in self.DEFAULT_TEXT_INSETS.items()}
        wrap_text = True
        if body_pr.get('anchor'):
            anchor = body_pr.get('anchor')
        for attr, key in [('lIns', 'left'), ('rIns', 'right'), ('tIns', 'top'), ('bIns', 'bottom')]:
            val = body_pr.get(attr)
            if val is not None:
                try:
                    padding[key] = self.emu_to_layout_px(int(val))
                except ValueError:
                    padding[key] = 0.0
        wrap_attr = body_pr.get('wrap')
        if wrap_attr and wrap_attr.lower() == 'none':
            wrap_text = False

        default_typeface = self._shape_default_typeface(shape)
        # 링크는 테마의 링크 색을 쓴다. 채운 도형 위에서도 읽히도록 도형 스타일이 있으면 그 색을 쓴다
        font_ref = shape.find('{*}style/a:fontRef', self.ns)
        link_color = self._resolve_color(font_ref, self.theme_colors) if font_ref is not None else None

        for p in shape.findall('.//a:p', self.ns):
            p_pr = p.find('a:pPr', self.ns)
            paragraph_info = self._inherited_paragraph(p_pr, list_styles)
            runs = []
            run_defaults = paragraph_info['default_run']

            for child in p:
                tag = self._strip_namespace(child.tag)
                if tag == 'r':
                    run_data = self._parse_text_run(child, zip_ref, slide_rels_path, run_defaults, link_color)
                    if run_data:
                        runs.append(run_data)
                elif tag == 'br':
                    runs.append({'text': '<br/>', 'is_break': True})
                elif tag == 'fld':
                    # 슬라이드 번호와 날짜는 a:fld 바로 아래에 저장된 글자를 쓴다
                    run_data = self._parse_text_run(child, zip_ref, slide_rels_path, run_defaults, link_color)
                    if run_data:
                        if child.get('type') == 'slidenum' and self.slide_number:
                            run_data['text'] = str(self.slide_number)
                        runs.append(run_data)

            for run_data in runs:
                fmt = run_data.get('formatting')
                if fmt and not fmt.get('font_family'):
                    fmt['font_family'] = default_typeface
                if fmt:
                    fmt['font_size'] = fmt['font_size'] * font_scale

            if runs:
                paragraph_info['runs'] = runs
                self._resolve_percent_spacing(paragraph_info, runs)
            else:
                paragraph_info['runs'] = []
                paragraph_info['is_empty'] = True
                inherited_size = run_defaults.get('font_size', 18.0)
                paragraph_info['empty_font_size'] = self._end_para_font_size(p, inherited_size) * font_scale
            if spacing_scale != 1.0:
                line_spacing = paragraph_info.get('line_spacing') or {'value': 1.2, 'unit': 'multiple'}
                paragraph_info['line_spacing'] = {**line_spacing, 'value': line_spacing['value'] * spacing_scale}
            paragraphs.append(paragraph_info)

        # 앞뒤의 빈 문단은 눈에 보이는 여백을 만들지 않으므로 제거
        while paragraphs and paragraphs[0].get('is_empty'):
            paragraphs.pop(0)
        while paragraphs and paragraphs[-1].get('is_empty'):
            paragraphs.pop()

        return paragraphs, anchor, padding, {'wrap_text': wrap_text}

    # === 미디어 추출 (이미지, 비디오, 오디오) - DPI 향상 ===

    def extract_media(self, zip_ref, rels_path, rel_id, slide_num) -> Optional[str]:
        """미디어를 원본 그대로 assets/에 복사하고 상대 경로를 돌려준다 (같은 파일은 한 번만)"""
        media_path, _ = self.resolve_relationship(zip_ref, rels_path, rel_id)
        if not media_path:
            return None
        if media_path not in zip_ref.NameToInfo:
            self.logger.warning('A picture or media file is missing from the deck: {name}', slide_num=slide_num, name=Path(media_path).name)
            return None

        if media_path not in self.media_cache:
            assets_dir = self.output_dir / "assets"
            assets_dir.mkdir(exist_ok=True)
            source = Path(media_path)
            name = re.sub(r'[^A-Za-z0-9._-]+', '_', source.name)
            taken = set(self.media_cache.values())
            if f"assets/{name}" in taken:
                name = f"{source.parent.name}_{len(taken)}_{name}"
            (assets_dir / name).write_bytes(zip_ref.read(media_path))
            self.media_cache[media_path] = f"assets/{name}"
            if source.suffix.lower() in UNSUPPORTED_IMAGES:
                self.logger.warning(
                    '{name} is a {kind} picture, which browsers cannot show. Replace it with PNG or SVG in PowerPoint.',
                    slide_num=slide_num, name=source.name, kind=source.suffix[1:].upper())
        return self.media_cache[media_path]

    # === 테이블 추출 (기존 코드 유지) ===

    def extract_table(self, graphic_frame, zip_ref, slide_rels_path) -> Optional[Dict]:
        """테이블 구조 및 스타일 추출"""
        tbl = graphic_frame.find('.//a:tbl', self.ns)
        if tbl is None:
            return None

        table_data = {
            'type': 'table',
            'rows': [],
            'col_widths': []
        }

        tbl_grid = tbl.find('.//a:tblGrid', self.ns)
        if tbl_grid is not None:
            for grid_col in tbl_grid.findall('.//a:gridCol', self.ns):
                width = int(grid_col.get('w', 0))
                table_data['col_widths'].append(self.emu_to_layout_px(width))

        tbl_pr = tbl.find('a:tblPr', self.ns)
        flags = {}
        style_elem = None
        guid = None
        if tbl_pr is not None:
            for flag in ('firstRow', 'lastRow', 'firstCol', 'lastCol', 'bandRow', 'bandCol'):
                flags[flag] = tbl_pr.get(flag) in ('1', 'true')
            style_id = tbl_pr.find('a:tableStyleId', self.ns)
            if style_id is not None and style_id.text:
                guid = style_id.text.strip()
                style_elem = self.table_styles.get(guid)
                if style_elem is None:
                    style_elem = builtin_table_style(guid.upper())
                if style_elem is None and guid.upper() not in (NO_TABLE_STYLE, GRID_TABLE_STYLE):
                    self.logger.warning("Table style is not stored in the deck, so its colours are missing",
                                        slide_num=self.slide_number)

        rows = tbl.findall('.//a:tr', self.ns)
        row_count = len(rows)
        col_count = max(1, len(table_data['col_widths']))

        for row_idx, tr in enumerate(rows):
            row_data = {
                'height': self.emu_to_layout_px(int(tr.get('h', 0))),
                'cells': []
            }

            for col_idx, tc in enumerate(tr.findall('.//a:tc', self.ns)):
                if tc.get('hMerge') in ('1', 'true') or tc.get('vMerge') in ('1', 'true'):
                    # 병합된 칸은 첫 칸의 colspan/rowspan이 이미 차지한다
                    continue
                cell_text, cell_anchor, _, cell_props = self.extract_text_with_formatting(tc, zip_ref, slide_rels_path)
                tc_pr = tc.find('a:tcPr', self.ns)

                styled = (
                    self._resolve_table_cell_style(style_elem, flags, row_idx, col_idx, row_count, col_count)
                    if style_elem is not None else None
                )

                if styled is not None:
                    borders = dict(styled['borders'])
                    borders.update(self.extract_cell_borders(tc))
                    fill = self.extract_cell_fill(tc)
                    if fill['type'] == 'none' and styled['fill'] is not None:
                        fill = styled['fill']
                    self._apply_table_text_style(cell_text, styled)
                else:
                    borders = self.extract_cell_borders(tc, default_border=guid is None or guid.upper() == GRID_TABLE_STYLE)
                    fill = self.extract_cell_fill(tc)

                cell_data = {
                    'text': cell_text,
                    'text_anchor': cell_anchor,
                    'text_padding': self.extract_cell_margins(tc_pr),
                    'text_props': cell_props,
                    'fill': fill,
                    'borders': borders,
                    'colspan': int(tc.get('gridSpan', 1)),
                    'rowspan': int(tc.get('rowSpan', 1)),
                    'vertical_align': tc_pr.get('anchor', 't') if tc_pr is not None else 't'
                }
                row_data['cells'].append(cell_data)

            table_data['rows'].append(row_data)

        self.logger.increment_table()
        return table_data

    @staticmethod
    def _apply_table_text_style(paragraphs: List[Dict], styled: Dict) -> None:
        """글자에 지정이 없을 때만 테이블 스타일의 글꼴, 색, 굵기를 적용"""
        for para in paragraphs:
            for run in para.get('runs', []):
                fmt = run.get('formatting')
                if not fmt:
                    continue
                for key in ('font_family', 'color', 'bold'):
                    if styled[key] is not None and key not in fmt['explicit']:
                        fmt[key] = styled[key]

    def _load_table_styles(self, zip_ref):
        """ppt/tableStyles.xml의 스타일 정의 로드"""
        try:
            styles_xml = ET.fromstring(zip_ref.read('ppt/tableStyles.xml'))
        except (KeyError, ET.ParseError):
            return

        for tbl_style in styles_xml.findall('.//a:tblStyle', self.ns):
            style_id = tbl_style.get('styleId')
            if style_id:
                self.table_styles[style_id] = tbl_style

    TABLE_BORDER_SIDES = (
        ('left', 'a:left', 'a:insideV'),
        ('right', 'a:right', 'a:insideV'),
        ('top', 'a:top', 'a:insideH'),
        ('bottom', 'a:bottom', 'a:insideH'),
    )

    def _table_style_parts(self, flags: Dict[str, bool], row_idx: int, col_idx: int,
                           row_count: int, col_count: int) -> List[str]:
        """셀에 적용할 테이블 스타일 파트를 우선순위가 낮은 순으로 반환"""
        parts = ['wholeTbl']

        if flags.get('bandRow'):
            start = 1 if flags.get('firstRow') else 0
            end = row_count - 1 if flags.get('lastRow') else row_count
            if start <= row_idx < end:
                parts.append('band1H' if (row_idx - start) % 2 == 0 else 'band2H')

        if flags.get('bandCol'):
            start = 1 if flags.get('firstCol') else 0
            end = col_count - 1 if flags.get('lastCol') else col_count
            if start <= col_idx < end:
                parts.append('band1V' if (col_idx - start) % 2 == 0 else 'band2V')

        if flags.get('firstCol') and col_idx == 0:
            parts.append('firstCol')
        if flags.get('lastCol') and col_idx == col_count - 1:
            parts.append('lastCol')
        if flags.get('firstRow') and row_idx == 0:
            parts.append('firstRow')
        if flags.get('lastRow') and row_idx == row_count - 1:
            parts.append('lastRow')

        return parts

    def _table_border_from_ln(self, ln) -> Optional[Dict]:
        """테이블 테두리 a:ln 을 CSS 값으로 변환"""
        if ln is None:
            return None

        # 스타일의 a:left/a:top 등은 a:ln 이나 테마 선(a:lnRef)을 감싸는 래퍼다
        if self._strip_namespace(ln.tag) not in ('ln', 'lnL', 'lnR', 'lnT', 'lnB'):
            line_ref = ln.find('a:lnRef', self.ns)
            ln = ln.find('a:ln', self.ns)
            if ln is None and line_ref is not None:
                return {'width': self._theme_line_width(line_ref.get('idx')),
                        'color': self.color_to_hex(line_ref), 'style': 'solid'}
            if ln is None:
                return None

        if ln.find('a:noFill', self.ns) is not None:
            return {'width': 0.0, 'color': '#000000', 'style': 'solid'}

        solid = ln.find('a:solidFill', self.ns)
        if solid is None:
            return None

        dash = ln.find('a:prstDash', self.ns)
        try:
            width = self.emu_to_layout_px(int(ln.get('w', 12700)))
        except ValueError:
            width = 1.0

        return {
            'width': width,
            'color': self.color_to_hex(solid),
            'style': self._dash_to_css(dash.get('val', 'solid')) if dash is not None else 'solid'
        }

    def _resolve_table_cell_style(self, style_elem, flags: Dict[str, bool], row_idx: int,
                                  col_idx: int, row_count: int, col_count: int) -> Dict:
        """테이블 스타일 파트를 겹쳐 셀의 채우기/테두리/글꼴 결정"""
        resolved: Dict = {'fill': None, 'borders': {}, 'bold': None, 'color': None, 'font_family': None}

        for part_name in self._table_style_parts(flags, row_idx, col_idx, row_count, col_count):
            part = style_elem.find(f'a:{part_name}', self.ns)
            if part is None:
                continue

            tx_style = part.find('a:tcTxStyle', self.ns)
            if tx_style is not None:
                if tx_style.get('b') in ('on', '1'):
                    resolved['bold'] = True
                elif tx_style.get('b') in ('off', '0'):
                    resolved['bold'] = False
                text_color = self._resolve_color(tx_style, self.theme_colors)
                if text_color:
                    resolved['color'] = text_color
                font_ref = tx_style.find('a:fontRef', self.ns)
                latin = tx_style.find('a:font/a:latin', self.ns)
                if latin is not None and latin.get('typeface'):
                    resolved['font_family'] = self._resolve_typeface(latin.get('typeface'))
                elif font_ref is not None and font_ref.get('idx') in ('major', 'minor'):
                    resolved['font_family'] = self.theme_fonts.get(font_ref.get('idx'))

            # 채우기는 a:fill로 직접 적거나 a:fillRef로 테마를 가리킨다
            cell_style = part.find('a:tcStyle', self.ns)
            fill_elem = cell_style.find('a:fill', self.ns) if cell_style is not None else None
            if fill_elem is not None and len(fill_elem):
                resolved['fill'] = self.extract_shape_fill(fill_elem)
            elif cell_style is not None and cell_style.find('a:fillRef', self.ns) is not None:
                resolved['fill'] = self.extract_shape_fill(cell_style, cell_style)

            tc_bdr = part.find('a:tcStyle/a:tcBdr', self.ns)
            if tc_bdr is None:
                continue

            for side, outer_tag, inner_tag in self.TABLE_BORDER_SIDES:
                is_outer = {
                    'left': col_idx == 0,
                    'right': col_idx == col_count - 1,
                    'top': row_idx == 0,
                    'bottom': row_idx == row_count - 1
                }[side]

                if part_name == 'wholeTbl':
                    ln = tc_bdr.find(outer_tag if is_outer else inner_tag, self.ns)
                else:
                    ln = tc_bdr.find(outer_tag, self.ns)
                    if ln is None and not is_outer:
                        ln = tc_bdr.find(inner_tag, self.ns)

                border = self._table_border_from_ln(ln)
                if border is not None:
                    resolved['borders'][side] = border

        return resolved

    # bodyPr/tcPr 에 값이 없을 때 적용되는 OOXML 기본 안쪽 여백(EMU)
    DEFAULT_TEXT_INSETS = {'left': 91440, 'right': 91440, 'top': 45720, 'bottom': 45720}

    def extract_cell_margins(self, tc_pr) -> Dict[str, float]:
        """테이블 셀 안쪽 여백 추출"""
        attrs = {'left': 'marL', 'right': 'marR', 'top': 'marT', 'bottom': 'marB'}
        margins = {}
        for side, attr in attrs.items():
            value = tc_pr.get(attr) if tc_pr is not None else None
            try:
                emu = int(value) if value is not None else self.DEFAULT_TEXT_INSETS[side]
            except ValueError:
                emu = self.DEFAULT_TEXT_INSETS[side]
            margins[side] = self.emu_to_layout_px(emu)
        return margins

    def extract_cell_fill(self, tc) -> Dict:
        """테이블 셀 채우기 색상 추출"""
        tc_pr = tc.find('.//a:tcPr', self.ns)
        if tc_pr is None:
            return {'type': 'none', 'color': '#FFFFFF'}

        fill = self.extract_shape_fill(tc_pr)
        if fill['type'] == 'image':
            self.logger.warning("Picture fills in table cells are not supported", slide_num=self.slide_number)
            return {'type': 'none', 'color': '#FFFFFF'}
        return fill

    def extract_cell_borders(self, tc, default_border: bool = False) -> Dict:
        """테이블 셀에 명시된 테두리 추출"""
        tc_pr = tc.find('.//a:tcPr', self.ns)
        borders = {}

        if tc_pr is not None:
            border_sides = {
                'left': 'a:lnL',
                'right': 'a:lnR',
                'top': 'a:lnT',
                'bottom': 'a:lnB'
            }

            for side_name, side_tag in border_sides.items():
                ln = tc_pr.find(side_tag, self.ns)
                border = self._table_border_from_ln(ln)
                if border is not None:
                    borders[side_name] = border
                elif default_border:
                    borders[side_name] = {'width': 1.0, 'color': '#000000', 'style': 'solid'}

        return borders

    # === 슬라이드 배경 처리 ===

    def _parse_background(self, zip_ref, part_path: str, theme_path: Optional[str]) -> Optional[Dict]:
        """파트(슬라이드/레이아웃/마스터)가 직접 정한 배경. 없으면 None."""
        part = self._part(zip_ref, part_path)
        bg = part.find('p:cSld/p:bg', self.ns) if part is not None else None
        if bg is None:
            return None

        bg_pr = bg.find('p:bgPr', self.ns)
        if bg_pr is not None:
            fill = next((c for c in bg_pr if self._strip_namespace(c.tag).endswith('Fill')), None)
            return self._background_from_fill(zip_ref, fill, rels_path_for(part_path), self.theme_colors)

        bg_ref = bg.find('p:bgRef', self.ns)
        if bg_ref is None:
            return None
        color = self.color_to_hex(bg_ref)
        # idx 1001부터는 테마의 배경 채우기 목록이고, phClr 자리에 bgRef의 색이 들어간다
        index = int(bg_ref.get('idx', 0)) - 1001
        fill = self.theme.background_fills[index] if 0 <= index < len(self.theme.background_fills) else None
        styled = None
        if fill is not None and theme_path:
            styled = self._background_from_fill(
                zip_ref, fill, rels_path_for(theme_path), {**self.theme_colors, 'phClr': color})
        return styled or {'type': 'solid', 'color': color}

    def _background_from_fill(self, zip_ref, fill: Optional[ET.Element], rels_path: str,
                              colors: Dict[str, str]) -> Optional[Dict]:
        """단색, 그라디언트, 그림 채우기를 배경 정보로 변환"""
        kind = self._strip_namespace(fill.tag) if fill is not None else ''
        if kind == 'solidFill':
            return {'type': 'solid', 'color': self._resolve_color(fill, colors)}
        if kind == 'gradFill':
            return self._parse_gradient(fill, colors)
        if kind == 'blipFill':
            rel_id = self._blip_embed_id(fill.find('a:blip', self.ns))
            path = self.extract_media(zip_ref, rels_path, rel_id, self.slide_number) if rel_id else None
            if path:
                image = {'type': 'image', 'path': path, 'color': self.theme_colors['bg1'],
                         'tile': fill.find('a:tile', self.ns) is not None}
                duotone = fill.find('a:blip/a:duotone', self.ns)
                if duotone is not None and len(duotone) == 2:
                    # 두 색조 그림: 밝은 쪽 색을 흑백 그림에 곱해 근사한다
                    light = ET.Element('light')
                    light.append(duotone[1])
                    image['tint'] = self._resolve_color(light, colors)
                return image
        return None

    def _resolve_background(self, zip_ref, *part_paths: Optional[str], theme_path: Optional[str]) -> Dict:
        """슬라이드 → 레이아웃 → 마스터 순으로 처음 정의된 배경"""
        for part_path in part_paths:
            background = self._parse_background(zip_ref, part_path, theme_path) if part_path else None
            if background:
                return background
        return {'type': 'solid', 'color': self.theme_colors['bg1']}

    # === 도형 처리 (Phase 2 통합) ===

    def _process_children(self, container, zip_ref, rels_path, elements: List[Dict],
                          transform_chain: List[Dict], is_template: bool = False) -> None:
        """spTree나 그룹의 자식을 문서 순서(=겹침 순서)대로 처리한다"""
        for child in container:
            tag = self._strip_namespace(child.tag)
            if tag == 'AlternateContent':
                # 새 기능(수식, 3D, 최신 차트)은 대체 그림을 함께 저장한다
                branch = next((b for b in reversed(list(child)) if len(b)), None)
                if any((data.get('uri') or '').endswith('/chartex') for data in child.iter(f"{{{self.ns['a']}}}graphicData")):
                    self.logger.warning('A newer PowerPoint chart (such as a map, waterfall or treemap) cannot be drawn. '
                                        'Paste it into the slide as a picture to keep it.', slide_num=self.slide_number)
                if branch is not None:
                    self._process_children(branch, zip_ref, rels_path, elements, transform_chain, is_template)
                continue
            # 레이아웃/마스터의 플레이스홀더는 안내 문구이므로 그리지 않는다
            if is_template and placeholder_of(child) is not None:
                continue

            try:
                if tag in ('sp', 'cxnSp'):
                    elements.append(self.process_shape(child, zip_ref, rels_path, transform_chain))
                elif tag == 'pic':
                    elements.append(self._process_picture(child, zip_ref, rels_path, transform_chain))
                elif tag == 'graphicFrame':
                    self._process_graphic_frame(child, zip_ref, rels_path, transform_chain, elements)
                elif tag == 'grpSp':
                    first = len(elements)
                    chain = transform_chain + [self._extract_group_transform(child)]
                    self._process_children(child, zip_ref, rels_path, elements, chain, is_template)
                    group_id = self._non_visual(child).get('id')
                    for element in elements[first:]:
                        element.setdefault('group_ids', []).append(group_id)
            except Exception as exc:
                self.logger.error('One part of the slide could not be converted and was left out', exception=exc, slide_num=self.slide_number)

    @staticmethod
    def _non_visual(shape) -> ET.Element:
        """도형의 cNvPr (ID, 이름, 대체 텍스트, 링크)"""
        for holder in shape:
            for child in holder:
                if child.tag.endswith('}cNvPr'):
                    return child
        return ET.Element('cNvPr')

    def _place(self, position: Dict, transform_chain: List[Dict]) -> Dict:
        """그룹 변환을 적용하고 회전 중심을 기준으로 좌표를 맞춘다"""
        if transform_chain:
            return self._apply_transform_chain(position, transform_chain)
        return self._align_position_to_pivot(position)

    def process_shape(self, shape, zip_ref, rels_path, transform_chain: List[Dict]) -> Dict:
        """도형 처리 (커스텀 지오메트리, 그림자, 반사 효과 포함)"""
        sp_pr = self.placeholders.shape_properties(shape)
        if sp_pr is None:
            sp_pr = shape.find('dsp:spPr', self.ns)
        style_elem = self.placeholders.shape_style(shape)
        if style_elem is None:
            style_elem = shape.find('dsp:style', self.ns)

        non_visual = self._non_visual(shape)
        paragraphs, text_anchor, text_padding, text_props = self.extract_text_with_formatting(shape, zip_ref, rels_path)
        shape_data = {
            'type': 'shape',
            'position': self._place(self.extract_shape_position(sp_pr), transform_chain),
            'fill': self.extract_shape_fill(sp_pr, style_elem),
            'border': self.extract_shape_border(sp_pr, style_elem),
            'paragraphs': paragraphs,
            'text_anchor': text_anchor,
            'text_padding': text_padding,
            'text_props': text_props,
            'text_transform': self._diagram_text_transform(shape, sp_pr),
            'custom_geometry': self.shape_converter.extract_custom_geometry(sp_pr),
            'shadow': self.effects.apply_shadow_effects(sp_pr),
            'reflection': self.effects.apply_reflection_effects(sp_pr),
            'hyperlink': self._resolve_link(non_visual.find('a:hlinkClick', self.ns), zip_ref, rels_path),
            'shape_id': non_visual.get('id'),
            'alt': non_visual.get('descr', ''),
            'z_index': self._next_z_index(),
        }
        preset = sp_pr.find('a:prstGeom', self.ns) if sp_pr is not None else None
        is_line = preset is not None and preset.get('prst') == 'line'
        if self._strip_namespace(shape.tag) == 'cxnSp' or is_line:
            shape_data['connector'] = self._extract_connector(sp_pr)

        fill = shape_data['fill']
        if fill.get('type') == 'image':
            if fill.get('rel_id'):
                shape_data['image'] = self.extract_media(zip_ref, rels_path, fill['rel_id'], self.slide_number)
                shape_data['image_crop'] = fill.get('crop')
                shape_data['image_stretch'] = fill.get('stretch')
                self.logger.increment_image()
            shape_data['fill'] = {'type': 'none'}

        self.logger.increment_shape()
        return shape_data

    def _process_picture(self, pic, zip_ref, rels_path, transform_chain: List[Dict]) -> Dict:
        """그림, 비디오, 오디오 처리"""
        sp_pr = self.placeholders.shape_properties(pic)
        non_visual = self._non_visual(pic)
        element = {
            'type': 'image',
            'position': self._place(self.extract_shape_position(sp_pr), transform_chain),
            'fill': self.extract_shape_fill(sp_pr),
            'border': self.extract_shape_border(sp_pr),
            'custom_geometry': self._picture_outline(sp_pr),
            'shadow': self.effects.apply_shadow_effects(sp_pr),
            'reflection': self.effects.apply_reflection_effects(sp_pr),
            'hyperlink': self._resolve_link(non_visual.find('a:hlinkClick', self.ns), zip_ref, rels_path),
            'shape_id': non_visual.get('id'),
            'alt': non_visual.get('descr', ''),
            'z_index': self._next_z_index()
        }

        blip_fill = pic.find('p:blipFill', self.ns)
        if blip_fill is not None:
            element['image_crop'] = self._extract_source_crop(blip_fill)
            element['image_stretch'] = blip_fill.find('a:stretch', self.ns) is not None
            rel_id = self._blip_embed_id(blip_fill.find('a:blip', self.ns))
            if rel_id:
                element['image'] = self.extract_media(zip_ref, rels_path, rel_id, self.slide_number)

        self._attach_playback(pic, element, zip_ref, rels_path)
        if element.get('image') and not element.get('video') and not element.get('audio'):
            self.logger.increment_image()
        return element

    def _picture_outline(self, sp_pr) -> Optional[Dict]:
        """사각형이 아닌 그림(원형 사진 등)만 윤곽으로 자른다"""
        preset = sp_pr.find('a:prstGeom', self.ns) if sp_pr is not None else None
        if preset is not None and preset.get('prst') == 'rect':
            return None
        return self.shape_converter.extract_custom_geometry(sp_pr)

    def _attach_playback(self, pic, element: Dict, zip_ref, rels_path) -> None:
        """그림이 비디오/오디오의 표지이면 재생할 파일이나 외부 링크를 붙인다"""
        for kind, tag in (('video', 'a:videoFile'), ('audio', 'a:audioFile')):
            source = pic.find(f'p:nvPicPr/p:nvPr/{tag}', self.ns)
            if source is None:
                continue
            embedded = pic.find('p:nvPicPr/p:nvPr//p14:media', self.ns)
            rel_id = embedded.get(f'{REL_NS}embed') if embedded is not None else None
            rel_id = rel_id or source.get(f'{REL_NS}link')
            target, _ = self.resolve_relationship(zip_ref, rels_path, rel_id)
            if target and target not in zip_ref.NameToInfo:
                # 온라인 비디오는 표지를 누르면 원래 주소로 간다
                url = safe_external_url(target)
                element['hyperlink'] = {'url': url} if url and '://' in url else element['hyperlink']
                self.logger.warning('A video is linked, not stored in the deck: {name}' if kind == 'video'
                                    else 'A sound is linked, not stored in the deck: {name}',
                                    slide_num=self.slide_number, name=target)
                return
            element[kind] = self.extract_media(zip_ref, rels_path, rel_id, self.slide_number)
            if element[kind]:
                playable = MEDIA_TYPES.get(Path(element[kind]).suffix.lower(), ('', False))[1]
                if not playable:
                    self.logger.warning('{name} may not play in browsers. MP4 or MP3 is safest.',
                                        slide_num=self.slide_number, name=Path(element[kind]).name)
                getattr(self.logger, f'increment_{kind}')()
            return

    def _process_graphic_frame(self, frame, zip_ref, rels_path, transform_chain: List[Dict],
                               elements: List[Dict]) -> None:
        """그래픽 프레임 처리 (차트, 테이블, SmartArt, 포함 개체의 미리 보기 그림)"""
        position = self._frame_position(frame)
        graphic_data = frame.find('a:graphic/a:graphicData', self.ns)
        uri = (graphic_data.get('uri') or '') if graphic_data is not None else ''

        if uri.endswith('/diagram'):
            self._process_diagram(frame, zip_ref, rels_path, position, transform_chain, elements)
            return

        preview = frame.find('.//p:oleObj//p:pic', self.ns)
        if preview is not None:
            elements.append(self._process_picture(preview, zip_ref, rels_path, transform_chain))
            return

        element = self.extract_table(frame, zip_ref, rels_path)
        if element is None:
            config = self.charts.extract_chart_from_graphic_frame(frame, rels_path)
            if config is None:
                if not uri.endswith('/chart'):
                    kind = uri.rstrip('/').rsplit('/', 1)[-1] or 'unknown'
                    self.logger.warning('Embedded object skipped (type: {kind}). It has no picture to show in its place.',
                                        slide_num=self.slide_number, kind=kind)
                return
            self.chart_counter += 1
            element = {'type': 'chart', 'chart_config': config,
                       'chart_id': f'chart_{self.slide_number}_{self.chart_counter}'}
        element['position'] = self._place(position, transform_chain)
        element['shape_id'] = self._non_visual(frame).get('id')
        element['z_index'] = self._next_z_index()
        elements.append(element)

    def _frame_position(self, frame) -> Dict:
        """프레임 좌표. 비어 있으면 상위 플레이스홀더의 위치를 쓴다."""
        position = self.extract_shape_position(frame.find('p:xfrm', self.ns))
        if position['width'] or position['height']:
            return position
        for ancestor in self.placeholders.ancestors(frame):
            inherited = self.extract_shape_position(ancestor.find('p:spPr', self.ns))
            if inherited['width']:
                return inherited
        return position

    def _process_diagram(self, frame, zip_ref, rels_path, position: Dict,
                         transform_chain: List[Dict], elements: List[Dict]) -> None:
        """SmartArt를 미리 배치된 drawing 파트의 도형으로 그리고, 없으면 글만 목록으로 남긴다"""
        data_path, drawing_path = self._resolve_diagram_paths(frame, zip_ref, rels_path)
        drawing_xml = self._part(zip_ref, drawing_path)
        if drawing_xml is None:
            data_xml = self._part(zip_ref, data_path)
            nodes = extract_nodes(data_xml) if data_xml is not None else []
            self.logger.warning("SmartArt has no saved drawing, so only its text was kept",
                                slide_num=self.slide_number)
            if nodes:
                elements.append({'type': 'smartart', 'nodes': nodes, 'z_index': self._next_z_index(),
                                 'position': self._place(position, transform_chain)})
                self.logger.increment_smartart()
            return

        # drawing 좌표는 프레임 원점 기준이므로 프레임 위치만큼 평행이동
        chain = transform_chain + [{
            'offset_x': position['x'], 'offset_y': position['y'],
            'origin_x': 0.0, 'origin_y': 0.0, 'scale_x': 1.0, 'scale_y': 1.0, 'rotation': 0.0
        }]
        # 다이어그램 도형의 blip은 슬라이드가 아니라 drawing 파트의 관계를 참조한다
        drawing_rels = rels_path_for(drawing_path)
        if drawing_rels not in zip_ref.NameToInfo:
            drawing_rels = rels_path
        frame_id = self._non_visual(frame).get('id')
        for shape in drawing_xml.findall('.//dsp:spTree/dsp:sp', self.ns):
            element = self.process_shape(shape, zip_ref, drawing_rels, chain)
            # drawing 안의 ID는 슬라이드 도형과 겹치므로 애니메이션 대상은 프레임이다
            element.update({'shape_id': None, 'group_ids': [frame_id]})
            elements.append(element)
        self.logger.increment_smartart()

    def _resolve_diagram_paths(self, frame, zip_ref, rels_path) -> Tuple[Optional[str], Optional[str]]:
        """dgm:relIds → 데이터 파트 → dsp:dataModelExt 순으로 (데이터, drawing) 경로 해결"""
        rel_ids = frame.find('.//{http://schemas.openxmlformats.org/drawingml/2006/diagram}relIds')
        data_id = rel_ids.get(f'{REL_NS}dm') if rel_ids is not None else None
        data_path, _ = self.resolve_relationship(zip_ref, rels_path, data_id) if data_id else (None, None)
        data_xml = self._part(zip_ref, data_path)
        if data_xml is None:
            return None, None

        extension = data_xml.find('.//dsp:dataModelExt', self.ns)
        drawing_id = extension.get('relId') if extension is not None else None
        drawing_path, _ = self.resolve_relationship(zip_ref, rels_path, drawing_id) if drawing_id else (None, None)
        return data_path, drawing_path

    def _extract_group_transform(self, grp_sp) -> Dict:
        """그룹 도형 변환 정보 추출"""
        xfrm = grp_sp.find('.//p:grpSpPr/a:xfrm', self.ns)
        if xfrm is None:
            return {
                'offset_x': 0.0,
                'offset_y': 0.0,
                'origin_x': 0.0,
                'origin_y': 0.0,
                'scale_x': 1.0,
                'scale_y': 1.0,
                'rotation': 0.0
            }

        def get_point(tag):
            elem = xfrm.find(f'a:{tag}', self.ns)
            if elem is None:
                return {'x': 0.0, 'y': 0.0}
            return {
                'x': self.emu_to_layout_px(int(elem.get('x', 0))),
                'y': self.emu_to_layout_px(int(elem.get('y', 0)))
            }

        def get_size(tag):
            elem = xfrm.find(f'a:{tag}', self.ns)
            if elem is None:
                return {'width': 0.0, 'height': 0.0}
            return {
                'width': self.emu_to_layout_px(int(elem.get('cx', 0))),
                'height': self.emu_to_layout_px(int(elem.get('cy', 0)))
            }

        off = get_point('off')
        ext = get_size('ext')
        ch_off = get_point('chOff')
        ch_ext = get_size('chExt')

        scale_x = ext['width'] / ch_ext['width'] if ch_ext['width'] else 1.0
        scale_y = ext['height'] / ch_ext['height'] if ch_ext['height'] else 1.0

        rotation = 0.0
        if xfrm.get('rot'):
            try:
                rotation = int(xfrm.get('rot')) / 60000
            except ValueError:
                rotation = 0.0

        pivot_x = off['x'] + (ext['width'] / 2.0)
        pivot_y = off['y'] + (ext['height'] / 2.0)

        return {
            'offset_x': off['x'],
            'offset_y': off['y'],
            'origin_x': ch_off['x'],
            'origin_y': ch_off['y'],
            'scale_x': scale_x if scale_x != 0 else 1.0,
            'scale_y': scale_y if scale_y != 0 else 1.0,
            'rotation': rotation,
            'pivot_x': pivot_x,
            'pivot_y': pivot_y,
            'ext_width': ext['width'],
            'ext_height': ext['height']
        }

    # === 메인 변환 프로세스 ===

    def convert(self):
        """메인 변환 프로세스. 성공하면 HTML 경로, 실패하면 None."""
        self.logger.info(f"Starting conversion: {self.pptx_path.name}")
        try:
            check_presentation(self.pptx_path)
            with zipfile.ZipFile(self.pptx_path, 'r') as zip_ref:
                self.charts = ChartExtractor(
                    zip_ref, self.logger,
                    resolve_color=lambda fill: self._resolve_color(fill, self.theme_colors),
                    theme_color=lambda name: self.theme_colors[name])
                self.shape_converter = ShapeGeometryConverter(self.ns, self.logger)
                self.effects = AnimationHandler(
                    self.ns, self.logger, resolve_color=lambda elem: self._resolve_color(elem, self.theme_colors))
                self._load_table_styles(zip_ref)
                converted = self._convert_slides(zip_ref)
                font_faces = FontManager(zip_ref, self.output_dir, self.logger).extract_embedded_fonts()

            if not converted:
                self.logger.critical("No slide could be converted")
                return None

            html_path = self._write_bundle(font_faces)
            self.logger.info(f"Conversion complete: {html_path}")
            self.logger.print_summary()
            self.logger.save_detailed_report(self.output_dir / f"{self.pptx_path.stem}_report.md")
            return html_path
        except InputError as exc:
            self.logger.critical(str(exc))
        except Exception as exc:
            self.logger.critical("Conversion failed", exception=exc)
        return None

    def _convert_slides(self, zip_ref) -> int:
        """모든 슬라이드를 변환하고 성공한 장수를 돌려준다"""
        presentation = self._part(zip_ref, 'ppt/presentation.xml')
        size = presentation.find('p:sldSz', self.ns)
        if size is not None:
            self.slide_size = {'width': int(size.get('cx')), 'height': int(size.get('cy'))}
        self.default_text_style = presentation.find('p:defaultTextStyle', self.ns)

        slides = []
        for slide_id in presentation.findall('p:sldIdLst/p:sldId', self.ns):
            path, _ = self.resolve_relationship(
                zip_ref, 'ppt/_rels/presentation.xml.rels', slide_id.get(f'{REL_NS}id'))
            slide_xml = self._part(zip_ref, path)
            hidden = slide_xml is not None and slide_xml.get('show') in ('0', 'false')
            if hidden and self.skip_hidden:
                self.logger.info(f"Left out hidden slide {path}")
                continue
            slides.append(path)
            if hidden:
                self.logger.warning("Hidden in PowerPoint but included here. The \"skip hidden slides\" option leaves it out.",
                                    slide_num=len(slides))

        self.slide_count = len(slides)
        self.slide_numbers = {path: number for number, path in enumerate(slides, 1)}
        self.logger.info(f"Found {len(slides)} slide(s)")

        converted = 0
        for number, path in enumerate(slides, 1):
            self.on_progress(number, len(slides))
            try:
                self.slides_data.append(self.process_slide(zip_ref, path, number))
                self.logger.increment_slide()
                converted += 1
            except Exception as exc:
                self.logger.error("Slide could not be converted", exception=exc, slide_num=number)
                # 뒤 슬라이드의 번호와 링크가 밀리지 않도록 빈 자리를 남긴다
                self.slides_data.append({'number': number, 'title': 'Slide could not be converted',
                                         'background': {'type': 'solid', 'color': '#FFFFFF'}, 'elements': []})
        self.logger.current_slide = None
        return converted

    def process_slide(self, zip_ref, slide_path: str, number: int) -> Dict:
        """단일 슬라이드 처리: 상속 준비 → 마스터/레이아웃 장식 → 슬라이드 내용"""
        self.slide_number = self.logger.current_slide = number
        self.z_index_counter = 1
        layout_path = self._related_part(zip_ref, slide_path, 'slideLayout')
        master_path = self._related_part(zip_ref, layout_path, 'slideMaster')
        slide_xml, layout_xml, master_xml = (
            self._part(zip_ref, path) for path in (slide_path, layout_path, master_path))
        if slide_xml is None:
            raise ValueError(f"Slide part is missing: {slide_path}")

        theme_path = self._apply_theme(zip_ref, master_path, layout_xml, slide_xml)
        self.placeholders = PlaceholderContext(layout_xml, master_xml, self.default_text_style)

        elements: List[Dict] = []
        # showMasterSp="0"은 상위 파트의 장식을 숨긴다
        show_layout = slide_xml.get('showMasterSp') not in ('0', 'false')
        show_master = show_layout and layout_xml is not None and layout_xml.get('showMasterSp') not in ('0', 'false')
        for part_xml, path, visible in ((master_xml, master_path, show_master), (layout_xml, layout_path, show_layout)):
            tree = part_xml.find('p:cSld/p:spTree', self.ns) if part_xml is not None and visible else None
            if tree is not None:
                self._process_children(tree, zip_ref, rels_path_for(path), elements, [], is_template=True)

        first_own = len(elements)
        tree = slide_xml.find('p:cSld/p:spTree', self.ns)
        if tree is not None:
            self._process_children(tree, zip_ref, rels_path_for(slide_path), elements, [])
        self._attach_animations(elements[first_own:], self.effects.extract_slide_animations(slide_xml))

        return {
            'number': number,
            'title': self._slide_title(tree),
            'background': self._resolve_background(zip_ref, slide_path, layout_path, master_path,
                                                   theme_path=theme_path),
            'elements': elements
        }

    @staticmethod
    def _attach_animations(elements: List[Dict], effects: Dict[str, Dict]) -> None:
        """도형 자신 또는 도형이 속한 그룹의 효과를 붙인다"""
        for element in elements:
            for target in [element.get('shape_id')] + element.get('group_ids', []):
                if target in effects:
                    element['animation'] = effects[target]
                    break

    def _slide_title(self, tree: Optional[ET.Element]) -> str:
        """목차와 화면 낭독기에 쓰는 제목 플레이스홀더의 글"""
        for shape in (tree if tree is not None else ()):
            ph = placeholder_of(shape)
            if ph is not None and ph.get('type') in ('title', 'ctrTitle'):
                return ' '.join(''.join(t.text or '' for t in shape.iterfind('.//a:t', self.ns)).split())
        return ''

    # === HTML 생성 (Phase 2 통합) ===

    def _write_bundle(self, font_faces: List[str]) -> Path:
        """슬라이드 데이터를 HTML/CSS/JS 파일로 저장"""
        stem = self.pptx_path.stem
        width = self.emu_to_layout_px(self.slide_size['width'])
        height = self.emu_to_layout_px(self.slide_size['height'])
        slides = [self._build_slide(slide) for slide in self.slides_data]
        scripts = [f'{stem}.js']
        if self.chart_counter:
            scripts.insert(0, vendor_chart_script(self.output_dir))

        page = build_page(title=stem, language=self._deck_language(), slides=slides, width=width, height=height,
                          stylesheet=f'{stem}.css', scripts=scripts)
        html_path = self.output_dir / f'{stem}.html'
        html_path.write_text(page, encoding='utf-8')
        (self.output_dir / f'{stem}.css').write_text(
            build_stylesheet(width, height, self.font_stacks, font_faces), encoding='utf-8')
        (self.output_dir / f'{stem}.js').write_text(viewer_script(), encoding='utf-8')
        return html_path

    def _deck_language(self) -> str:
        """덱의 글자에 가장 많이 쓰인 언어"""
        return self.languages.most_common(1)[0][0] if self.languages else 'en'

    def _build_slide(self, slide: Dict) -> str:
        """슬라이드 한 장의 마크업"""
        self.slide_number = slide['number']
        parts = []
        for element in slide['elements']:
            if element['type'] == 'chart':
                parts.append(self._build_chart_element(element))
            elif element['type'] == 'smartart':
                parts.append(render_nodes(element['nodes'], element['position'], element['z_index']))
            elif element['type'] == 'table':
                parts.append(self.generate_table_html(element))
            else:
                parts.append(self.generate_element_html(element))

        number = slide['number']
        label = f"Slide {number}" + (f": {slide['title']}" if slide['title'] else '')
        return (
            f'<section class="slide{" active" if number == 1 else ""}" data-slide="{number}" '
            f'aria-label="{html.escape(label, quote=True)}" '
            f'style="{self._build_background_style(slide["background"])}">{"".join(parts)}</section>'
        )

    def generate_element_html(self, element: Dict) -> str:
        """도형, 텍스트, 그림, 미디어 요소의 마크업"""
        pos = element['position']
        styles = self._box_styles(element)

        transforms = []
        if pos.get('rotation'):
            transforms.append(f"rotate({pos['rotation']:.3f}deg)")
        if pos.get('flip_h'):
            transforms.append("scaleX(-1)")
        if pos.get('flip_v'):
            transforms.append("scaleY(-1)")
        if transforms:
            styles.append(f"transform: {' '.join(transforms)}")

        outline = self._build_outline(element)
        edge = ''
        if not outline:
            styles.extend(self._rectangle_fill(element['fill']))
            edge = self._rectangle_edge(element)
        is_visible = bool(outline or element.get('image') or element['fill']['type'] != 'none'
                          or element['border']['width'])
        # 채우기 없는 글상자의 그림자는 글자에 걸리므로 상자에는 그리지 않는다
        if element.get('shadow') and is_visible:
            styles.append(shadow_css(element['shadow'], follows_outline=bool(outline or element.get('image')),
                                     line_width=element['border']['width']))
        if element.get('reflection'):
            styles.append(element['reflection'])

        content = outline + self._build_media(element, clipped=bool(outline)) + edge + self._build_text_block(element)
        classes = 'ppt-element ppt-animated' if element.get('animation') else 'ppt-element'
        markup = (f'<div class="{classes}" data-shape-id="{html.escape(element.get("shape_id") or "", quote=True)}" '
                  f'style="{"; ".join(styles)}">{content}</div>')
        if element.get('hyperlink'):
            label = element.get('alt') or ''
            aria = f' aria-label="{html.escape(label, quote=True)}"' if label and not element.get('paragraphs') else ''
            markup = f'<a {anchor_attributes(element["hyperlink"])} class="ppt-link"{aria}>{markup}</a>'
        return markup

    def _build_outline(self, element: Dict) -> str:
        """연결선이나 사각형이 아닌 도형의 SVG"""
        if element.get('connector'):
            return self._build_connector_svg(element)
        if not element.get('custom_geometry'):
            return ''
        uid = f"s{self.slide_number}-{element['z_index']}"
        image = None
        if element.get('image'):
            image = {'href': file_url(element['image']), 'crop': element.get('image_crop'), 'alt': element.get('alt')}
        return self.shape_converter.build_svg(
            element['custom_geometry'], element['fill'], element['border'], uid, image=image)

    def _rectangle_fill(self, fill: Dict) -> List[str]:
        """사각형 도형의 채우기"""
        if fill['type'] == 'solid':
            return [f"background-color: {fill['color']}"]
        if fill['type'] == 'gradient' and fill.get('gradient'):
            return [f"background: {self._build_gradient_css(fill)}"]
        return []

    @staticmethod
    def _rectangle_edge(element: Dict) -> str:
        """
        사각형 도형의 테두리. 도형 가장자리에 선의 가운데가 오도록 글 뒤에 따로 그린다.
        도형 자신의 CSS border로 그리면 선 굵기만큼 글상자가 좁아진다.
        """
        border, pos = element['border'], element['position']
        line = border['width']
        if line <= 0:
            return ''
        side, inset = 'border', f"{-line / 2:.2f}px"
        # 선처럼 한쪽 치수가 테두리보다 얇은 도형은 변 하나만 그린다
        if pos.get('height', 0.0) < line:
            side, inset = 'border-top', f"{(pos.get('height', 0.0) - line) / 2:.2f}px 0 auto"
        elif pos.get('width', 0.0) < line:
            side, inset = 'border-left', f"0 auto 0 {(pos.get('width', 0.0) - line) / 2:.2f}px"
        return (f'<span class="ppt-edge" style="inset: {inset}; {side}: {line:.2f}px '
                f"{border.get('style', 'solid')} {border.get('color', '#000000')}\"></span>")

    def _build_media(self, element: Dict, clipped: bool) -> str:
        """그림, 비디오, 오디오. 윤곽으로 잘린 그림은 SVG 안에 이미 들어 있다."""
        for kind in ('video', 'audio'):
            if not element.get(kind):
                continue
            source = file_url(element[kind])
            mime = MEDIA_TYPES.get(Path(element[kind]).suffix.lower(), ('', False))[0]
            poster = f' poster="{file_url(element["image"])}"' if kind == 'video' and element.get('image') else ''
            label = html.escape(element.get('alt') or kind.capitalize(), quote=True)
            return (f'<{kind} controls preload="metadata"{poster} aria-label="{label}" class="ppt-{kind}">'
                    f'<source src="{source}"{f" type={chr(34)}{mime}{chr(34)}" if mime else ""}>'
                    f'<a href="{source}">Download the {kind}</a></{kind}>')
        if not element.get('image') or clipped:
            return ''

        alt = html.escape(element.get('alt') or '', quote=True)
        crop = element.get('image_crop')
        if not crop:
            fit = 'fill' if element.get('image_stretch') else 'contain'
            return (f'<img src="{file_url(element["image"])}" alt="{alt}" loading="lazy" '
                    f'style="width: 100%; height: 100%; object-fit: {fit}">')

        left, top = crop.get('l', 0.0), crop.get('t', 0.0)
        visible_width = max(0.0001, 1.0 - left - crop.get('r', 0.0))
        visible_height = max(0.0001, 1.0 - top - crop.get('b', 0.0))
        # srcRect은 잘라낸 영역만 도형 크기에 맞춰 늘리므로 확대 후 오프셋으로 재현
        return (
            '<span style="position: absolute; inset: 0; display: block; overflow: hidden">'
            f'<img src="{file_url(element["image"])}" alt="{alt}" loading="lazy" style="position: absolute; '
            f'width: {100 / visible_width:.4f}%; height: {100 / visible_height:.4f}%; '
            f'left: {-left / visible_width * 100:.4f}%; top: {-top / visible_height * 100:.4f}%; object-fit: fill">'
            '</span>')

    def _has_oversized_word(self, paragraphs: List[Dict], width: float) -> bool:
        """
        상자보다 훨씬 긴 단어(주소 등)가 있는지 어림한다. 그런 단어만 중간에서 끊는다.
        대체 글꼴이 조금 넓어서 넘치는 단어는 끊지 않고 살짝 넘치게 둔다.
        """
        for para in paragraphs:
            room = width - para.get('margin_left', 0.0) - para.get('margin_right', 0.0)
            word = 0.0
            for run in para.get('runs', []):
                size = self._pt_to_px(run.get('formatting', {}).get('font_size', 18))
                for char in ' ' if run.get('is_break') else run.get('text', ''):
                    # 공백, 붙임표, 한중일 글자 뒤에서는 브라우저가 줄을 바꿀 수 있다
                    if char.isspace() or char == '-' or char >= '\u1100' and not '\u1e00' <= char <= '\u2bff':
                        word = 0.0
                    else:
                        word += size * (0.68 if char.isupper() else 0.52)
                    if word > room * 1.25:
                        return True
        return False

    def _build_text_block(self, element: Dict) -> str:
        """도형 안의 글. 세로 정렬과 안쪽 여백만 도형마다 다르다."""
        wrap_text = (element.get('text_props') or {}).get('wrap_text', True)
        paragraphs_html = self._render_paragraphs(element.get('paragraphs', []), wrap_text=wrap_text)
        if not paragraphs_html:
            return ''

        pos = element['position']
        anchor = element.get('text_anchor', 't')
        padding = element.get('text_padding', {})
        wrapper_styles = []
        if anchor in ('ctr', 'b'):
            wrapper_styles.append(f"justify-content: {'center' if anchor == 'ctr' else 'flex-end'}")
        if any(padding.values()):
            wrapper_styles.append('padding: ' + ' '.join(
                f"{padding.get(side, 0.0):.2f}px" for side in ('top', 'right', 'bottom', 'left')))
        # PowerPoint는 좌우로 뒤집은 도형의 글자를 뒤집지 않고, 상하 반전은 글자를 180도 돌린다
        unflip = []
        if pos.get('flip_h'):
            unflip.append('scaleX(-1)')
        if pos.get('flip_v'):
            unflip.append('scaleX(-1)')
        text_transform = element.get('text_transform')
        if text_transform:
            text_width = pos.get('width', 0.0) * text_transform['width_ratio']
            text_height = pos.get('height', 0.0) * text_transform['height_ratio']
            wrapper_styles.extend([
                "position: absolute",
                f"left: {50 + text_transform['offset_x'] * 100:.2f}%",
                f"top: {50 + text_transform['offset_y'] * 100:.2f}%",
                f"width: {text_width:.2f}px",
                f"height: {text_height:.2f}px",
                f"transform: translate(-50%, -50%) rotate({text_transform['rotation']:.3f}deg)",
            ])
        elif len(unflip) == 1:
            wrapper_styles.append(f"transform: {unflip[0]}")

        wrapper_attr = f' style="{"; ".join(wrapper_styles)}"' if wrapper_styles else ''
        inner_attr = '' if wrap_text else ' style="white-space: nowrap; width: fit-content"'
        text_width = pos.get('width', 0.0) - padding.get('left', 0.0) - padding.get('right', 0.0)
        if wrap_text and not text_transform and self._has_oversized_word(element['paragraphs'], text_width):
            inner_attr = ' style="overflow-wrap: break-word"'
        return (f'<div class="ppt-text-block"{wrapper_attr}>'
                f'<div class="ppt-text-inner"{inner_attr}>{paragraphs_html}</div></div>')

    def generate_table_html(self, table_data: Dict) -> str:
        """테이블 HTML 생성"""
        pos = table_data['position']
        table_width = pos.get('width') or sum(table_data.get('col_widths', []))

        table_styles = [
            *self._box_styles(table_data),
            f"width: {table_width:.2f}px",
            "border-collapse: collapse",
            "table-layout: fixed"
        ]

        colgroup_html = ''.join([
            f'<col style="width: {width:.2f}px;">'
            for width in table_data.get('col_widths', [])
        ])

        rows_html = []
        for row in table_data['rows']:
            cells_html = []

            for cell in row['cells']:
                cell_styles = []

                if cell['fill']['type'] == 'solid':
                    cell_styles.append(f"background-color: {cell['fill']['color']}")
                elif cell['fill']['type'] == 'gradient':
                    cell_styles.append(f"background: {self._build_gradient_css(cell['fill'])}")

                if cell['borders']:
                    for side, border in cell['borders'].items():
                        if border['width'] <= 0:
                            continue
                        cell_styles.append(f"border-{side}: {border['width']:.2f}px {border['style']} {border['color']}")

                v_align_map = {'t': 'top', 'ctr': 'middle', 'b': 'bottom'}
                v_align = v_align_map.get(cell['vertical_align'], 'top')
                cell_styles.append(f"vertical-align: {v_align}")
                padding = cell.get('text_padding', {})
                pad_top = padding.get('top', 5.0)
                pad_right = padding.get('right', 5.0)
                pad_bottom = padding.get('bottom', 5.0)
                pad_left = padding.get('left', 5.0)
                cell_styles.append(f"padding: {pad_top:.2f}px {pad_right:.2f}px {pad_bottom:.2f}px {pad_left:.2f}px")
                cell_props = cell.get('text_props') or {}
                if not cell_props.get('wrap_text', True):
                    cell_styles.append("white-space: nowrap")
                    cell_styles.append("overflow: visible")
                else:
                    cell_styles.append("overflow: hidden")

                cell_html = self._render_paragraphs(cell.get('text', []), wrap_text=cell_props.get('wrap_text', True))

                colspan_attr = f' colspan="{cell["colspan"]}"' if cell['colspan'] > 1 else ''
                rowspan_attr = f' rowspan="{cell["rowspan"]}"' if cell['rowspan'] > 1 else ''
                cells_html.append(f'<td{colspan_attr}{rowspan_attr} style="{"; ".join(cell_styles)}">{cell_html}</td>')

            rows_html.append(f'<tr style="height: {row["height"]:.2f}px">{"".join(cells_html)}</tr>')

        return (
            f'<table class="ppt-element ppt-table{" ppt-animated" if table_data.get("animation") else ""}" style="{"; ".join(table_styles)}">'
            f'<colgroup>{colgroup_html}</colgroup>'
            f'{"".join(rows_html)}'
            f'</table>'
        )

    # Office 전용 폰트(Aptos 등)는 시스템에 없을 수 있으므로 유사 폰트로 대체
    FONT_ALIASES = {
        'aptos display': ['Aptos', 'Segoe UI Variable Display', 'Segoe UI'],
        'aptos': ['Segoe UI Variable Text', 'Segoe UI'],
        'aptos narrow': ['Aptos', 'Segoe UI'],
        'aptos serif': ['Georgia'],
        'aptos mono': ['Consolas'],
        'calibri': ['Carlito', 'Segoe UI'],
        'calibri light': ['Calibri', 'Carlito', 'Segoe UI'],
        'cambria': ['Caladea', 'Georgia'],
    }

    SERIF_HINTS = ('serif', 'times', 'georgia', 'garamond', 'cambria', 'palatino',
                   'book antiqua', 'batang', 'myeongjo', 'song', 'ming')
    MONOSPACE_HINTS = ('mono', 'courier', 'consolas', 'menlo')

    def _shape_default_typeface(self, shape) -> str:
        """어느 층도 글꼴을 정하지 않았을 때 쓰는 테마 글꼴"""
        ph = placeholder_of(shape)
        kind = 'major' if ph is not None and base_type(ph.get('type')) == 'title' else 'minor'
        return self.theme_fonts.get(kind) or 'Calibri'

    def _resolve_percent_spacing(self, paragraph_info: Dict, runs: List[Dict]) -> None:
        """spcPct 값을 문단 최대 글자 크기 기준 픽셀로 변환"""
        if paragraph_info.get('space_before_pct') is None and paragraph_info.get('space_after_pct') is None:
            return

        max_pt = 0.0
        for run in runs:
            if run.get('is_break'):
                continue
            try:
                max_pt = max(max_pt, float(run.get('formatting', {}).get('font_size', 18)))
            except (TypeError, ValueError):
                continue
        base_px = self._pt_to_px(max_pt or 18.0)

        if paragraph_info.get('space_before_pct') is not None:
            paragraph_info['space_before'] = base_px * paragraph_info['space_before_pct']
        if paragraph_info.get('space_after_pct') is not None:
            paragraph_info['space_after'] = base_px * paragraph_info['space_after_pct']

    def _end_para_font_size(self, para_elem, inherited: float = 18.0) -> float:
        """빈 문단의 줄 높이를 결정하는 endParaRPr 글자 크기 (pt)"""
        end_rpr = para_elem.find('a:endParaRPr', self.ns)
        if end_rpr is not None and end_rpr.get('sz'):
            try:
                return int(end_rpr.get('sz')) / 100
            except ValueError:
                pass
        return inherited

    def _blip_embed_id(self, blip) -> Optional[str]:
        """blip의 관계 ID. SVG 원본이 있으면 대체용 래스터보다 먼저 쓴다."""
        if blip is None:
            return None
        svg_blip = blip.find('.//{http://schemas.microsoft.com/office/drawing/2016/SVG/main}svgBlip')
        svg_id = svg_blip.get(f'{REL_NS}embed') if svg_blip is not None else None
        return svg_id or blip.get(f'{REL_NS}embed')

    def _extract_source_crop(self, blip_fill) -> Dict[str, float]:
        """a:srcRect의 크롭 비율 추출 (1/100000 단위 → 0~1 비율)"""
        crop: Dict[str, float] = {}
        src_rect = blip_fill.find('a:srcRect', self.ns)
        if src_rect is None:
            return crop

        for attr in ('l', 'r', 't', 'b'):
            raw = src_rect.get(attr)
            if raw is None:
                continue
            try:
                value = int(raw) / 100000
            except ValueError:
                continue
            if value:
                crop[attr] = value
        return crop

    @classmethod
    def _build_font_stack(cls, font_family: Optional[str], east_asian: Optional[str] = None) -> str:
        """폰트 이름을 CSS 폴백 스택으로 변환"""
        name = (font_family or 'Arial').strip() or 'Arial'
        lowered = name.lower()
        if any(hint in lowered for hint in cls.MONOSPACE_HINTS):
            generic = ['Courier New', 'monospace']
        elif any(hint in lowered for hint in cls.SERIF_HINTS) and 'sans' not in lowered:
            generic = ['Georgia', 'Times New Roman', 'serif']
        else:
            generic = ['Segoe UI', 'Helvetica Neue', 'Arial', 'sans-serif']

        stack: List[str] = []
        for candidate in [name, east_asian] + cls.FONT_ALIASES.get(lowered, []) + generic:
            if candidate and candidate.lower() not in {existing.lower() for existing in stack}:
                stack.append(candidate)

        return ', '.join(
            family if family in ('serif', 'sans-serif', 'monospace')
            else css_family_name(family)
            for family in stack
        )

    def _font_stack(self, font_family: Optional[str], east_asian: Optional[str] = None) -> str:
        """폴백 스택은 변환기가 만든 것이므로 변수로 한 번만 정의한다"""
        stack = self._build_font_stack(font_family, east_asian)
        for slug, existing in self.font_stacks.items():
            if existing == stack:
                return f"var(--font-{slug})"
        slug = re.sub(r'[^a-z0-9]+', '-', (font_family or 'Arial').lower()).strip('-') or 'font'
        if slug in self.font_stacks:
            slug = f"{slug}-{len(self.font_stacks)}"
        self.font_stacks[slug] = stack
        return f"var(--font-{slug})"

    @staticmethod
    def _escape_html(text):
        """HTML 특수 문자 이스케이프"""
        return (text
                .replace('&', '&amp;')
                .replace('<', '&lt;')
                .replace('>', '&gt;')
                .replace('"', '&quot;')
                .replace("'", '&#39;'))


def _dpi(value: str) -> int:
    number = int(value)
    if number <= 0:
        raise ValueError
    return number


def main() -> int:
    """CLI 진입점"""
    parser = argparse.ArgumentParser(description='Convert a PowerPoint .pptx deck to HTML.')
    parser.add_argument('input', type=Path, help='the .pptx file')
    parser.add_argument('output_directory', type=Path, nargs='?', help='where to write (default: next to the deck)')
    parser.add_argument('dpi', type=_dpi, nargs='?', default=150,
                        help='accepted for older scripts; pictures always keep their original resolution')
    parser.add_argument('--single-file', action='store_true',
                        help='also write <name>.single.html with everything embedded, ready to email')
    parser.add_argument('--skip-hidden', action='store_true', help='leave out slides hidden in PowerPoint')
    args = parser.parse_args()

    try:
        check_presentation(args.input)
    except InputError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1

    log_file = args.output_directory / "conversion.log" if args.output_directory else None
    converter = EnhancedPPTXToHTMLV2(args.input, args.output_directory, args.dpi, log_file, args.skip_hidden)
    result = converter.convert()
    if result is None:
        print("\n❌ Conversion failed. The messages above say why.", file=sys.stderr)
        return 1

    print(f"📂 Output: {result}")
    if args.single_file:
        print(f"📄 Single file: {write_single_file(result)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
