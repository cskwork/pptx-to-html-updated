"""
테마: 마스터마다 다른 색, 글꼴, 선 굵기, 배경 채우기를 읽는다.
"""

import re
from typing import Dict, List, Optional
from xml.etree import ElementTree as ET

A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'

DEFAULT_SCHEME = {
    'dk1': '#000000', 'lt1': '#FFFFFF', 'dk2': '#44546A', 'lt2': '#E7E6E6',
    'accent1': '#4472C4', 'accent2': '#ED7D31', 'accent3': '#A5A5A5',
    'accent4': '#FFC000', 'accent5': '#5B9BD5', 'accent6': '#70AD47',
    'hlink': '#0563C1', 'folHlink': '#954F72'
}
DEFAULT_COLOR_MAP = {'tx1': 'dk1', 'tx2': 'dk2', 'bg1': 'lt1', 'bg2': 'lt2'}

# 색 보정이 필요해 이름 그대로 CSS에 넘길 수 없는 프리셋 색
PRESET_COLORS = {
    'black': '#000000', 'white': '#FFFFFF', 'red': '#FF0000', 'green': '#008000', 'blue': '#0000FF',
    'yellow': '#FFFF00', 'cyan': '#00FFFF', 'aqua': '#00FFFF', 'magenta': '#FF00FF', 'fuchsia': '#FF00FF',
    'orange': '#FFA500', 'purple': '#800080', 'pink': '#FFC0CB', 'brown': '#A52A2A', 'navy': '#000080',
    'teal': '#008080', 'lime': '#00FF00', 'maroon': '#800000', 'olive': '#808000', 'silver': '#C0C0C0',
    'gold': '#FFD700', 'gray': '#808080', 'dkGray': '#A9A9A9', 'ltGray': '#D3D3D3', 'dkBlue': '#00008B',
    'dkRed': '#8B0000', 'dkGreen': '#006400', 'ltBlue': '#ADD8E6', 'ltGreen': '#90EE90'
}


_HEX_COLOR = re.compile(r'[0-9A-Fa-f]{6}')


def hex_color(value: Optional[str], fallback: str = '000000') -> str:
    """덱에 적힌 색을 '#RRGGBB'로 바꾼다. 여섯 자리 16진수가 아니면 HTML에 닿지 않게 버린다."""
    return '#' + (value if value and _HEX_COLOR.fullmatch(value) else fallback)


class Theme:
    """테마 파트 하나. 색 이름은 마스터의 색 대응표(clrMap)를 거쳐야 실제 색이 된다."""

    def __init__(self, theme_xml: Optional[ET.Element] = None):
        self.scheme = dict(DEFAULT_SCHEME)
        self.fonts = {'major': 'Calibri Light', 'minor': 'Calibri'}
        self.line_widths_emu: List[int] = []
        self.background_fills: List[ET.Element] = []
        if theme_xml is None:
            return

        for color in theme_xml.iterfind(f'{A}themeElements/{A}clrScheme/*'):
            value = color.find('*')
            if value is not None:
                # sysClr은 저장 당시의 실제 색을 lastClr에 남긴다
                name = color.tag.split('}')[-1]
                self.scheme[name] = hex_color(value.get('lastClr') or value.get('val'),
                                              self.scheme.get(name, '#000000')[1:])
        for key in ('major', 'minor'):
            latin = theme_xml.find(f'{A}themeElements/{A}fontScheme/{A}{key}Font/{A}latin')
            if latin is not None and latin.get('typeface'):
                self.fonts[key] = latin.get('typeface')
        formats = f'{A}themeElements/{A}fmtScheme'
        self.line_widths_emu = [int(ln.get('w', 0)) for ln in theme_xml.iterfind(f'{formats}/{A}lnStyleLst/{A}ln')]
        self.background_fills = list(theme_xml.iterfind(f'{formats}/{A}bgFillStyleLst/*'))

    def colors(self, *color_maps: Optional[ET.Element]) -> Dict[str, str]:
        """마스터의 clrMap과 슬라이드의 재정의를 차례로 적용한 이름 → hex"""
        mapping = dict(DEFAULT_COLOR_MAP)
        for color_map in color_maps:
            if color_map is not None:
                mapping.update(color_map.attrib)
        resolved = dict(self.scheme)
        for name, source in mapping.items():
            resolved[name] = self.scheme.get(source, self.scheme.get(name, '#000000'))
        return resolved


def color_map_override(part_xml: Optional[ET.Element]) -> Optional[ET.Element]:
    """슬라이드나 레이아웃이 색 대응을 바꾸면 그 표를 돌려준다"""
    if part_xml is None:
        return None
    return part_xml.find(f'{P}clrMapOvr/{A}overrideClrMapping')


NO_TABLE_STYLE = '{2D5ABB26-0587-4C30-8999-92F81FD0307C}'
GRID_TABLE_STYLE = '{5940675A-B579-460E-94D1-54222C63F5DA}'

# PowerPoint 기본 표 스타일은 파일에 정의 없이 GUID만 저장된다 (보통 스타일 2)
_MEDIUM_STYLE_2 = {
    '{073A0DAA-6AF3-43AB-8588-CEC1D06C72B9}': 'dk1',
    '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}': 'accent1',
    '{21E4AEA4-8DFA-4A89-87EB-49C32662AFE0}': 'accent2',
    '{F5AB1C69-6EDB-4FF4-983F-18BD219EF322}': 'accent3',
    '{00A15C55-8517-42AA-B614-E9B94910E393}': 'accent4',
    '{7DF18680-E054-41AD-8BC1-D1AEF772440D}': 'accent5',
    '{93296810-A885-4BE3-A3E7-6D5BEEA58F35}': 'accent6',
}


def builtin_table_style(style_id: str) -> Optional[ET.Element]:
    """파일에 정의가 없는 기본 표 스타일을 같은 형식의 XML로 만든다"""
    color = _MEDIUM_STYLE_2.get(style_id)
    if color is None:
        return None

    def fill(tint: str = '') -> str:
        modifier = f'<a:tint val="{tint}"/>' if tint else ''
        return f'<a:fill><a:solidFill><a:schemeClr val="{color}">{modifier}</a:schemeClr></a:solidFill></a:fill>'

    def line(side: str, width: int = 12700) -> str:
        return (f'<a:{side}><a:ln w="{width}"><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></a:ln></a:{side}>')

    bold_light = '<a:tcTxStyle b="on"><a:schemeClr val="lt1"/></a:tcTxStyle>'
    borders = ''.join(line(side) for side in ('left', 'right', 'top', 'bottom', 'insideH', 'insideV'))
    strong = f'<a:tcStyle><a:tcBdr/>{fill()}</a:tcStyle>'
    band = f'<a:tcStyle><a:tcBdr/>{fill("40000")}</a:tcStyle>'
    return ET.fromstring(
        f'<a:tblStyle xmlns:a="{A[1:-1]}" styleId="{style_id}">'
        f'<a:wholeTbl><a:tcTxStyle><a:fontRef idx="minor"/><a:schemeClr val="dk1"/></a:tcTxStyle>'
        f'<a:tcStyle><a:tcBdr>{borders}</a:tcBdr>{fill("20000")}</a:tcStyle></a:wholeTbl>'
        f'<a:band1H>{band}</a:band1H><a:band1V>{band}</a:band1V>'
        f'<a:firstCol>{bold_light}{strong}</a:firstCol><a:lastCol>{bold_light}{strong}</a:lastCol>'
        f'<a:firstRow>{bold_light}<a:tcStyle><a:tcBdr>{line("bottom", 38100)}</a:tcBdr>{fill()}</a:tcStyle></a:firstRow>'
        f'<a:lastRow>{bold_light}<a:tcStyle><a:tcBdr>{line("top", 38100)}</a:tcBdr>{fill()}</a:tcStyle></a:lastRow>'
        '</a:tblStyle>'
    )
