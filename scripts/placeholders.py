"""
플레이스홀더 상속: 슬라이드 도형이 레이아웃과 마스터의 어느 도형을 따르는지 찾는다.
"""

from typing import List, Optional
from xml.etree import ElementTree as ET

A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
P = 'http://schemas.openxmlformats.org/presentationml/2006/main'

_FOOTER_TYPES = {'dt', 'ftr', 'sldNum', 'hdr'}
_SP_PR_GROUPS = {
    'xfrm': 'xfrm',
    'prstGeom': 'geometry', 'custGeom': 'geometry',
    'noFill': 'fill', 'solidFill': 'fill', 'gradFill': 'fill', 'blipFill': 'fill',
    'pattFill': 'fill', 'grpFill': 'fill',
    'ln': 'line',
    'effectLst': 'effect', 'effectDag': 'effect',
}


# 도형 스타일(p:style)이 정하는 묶음. 스타일이 있으면 더 먼 상위의 값은 가려진다.
_STYLED_GROUPS = {'fill', 'line', 'effect'}


def placeholder_of(shape: ET.Element) -> Optional[ET.Element]:
    return shape.find(f'./*/{{{P}}}nvPr/{{{P}}}ph')


def base_type(ph_type: Optional[str]) -> str:
    """마스터가 정의하는 다섯 종류로 정규화한다"""
    if ph_type in ('title', 'ctrTitle'):
        return 'title'
    return ph_type if ph_type in _FOOTER_TYPES else 'body'


def _shape_properties(shape: ET.Element) -> Optional[ET.Element]:
    return shape.find(f'{{{P}}}spPr')


def _quick_style(shape: ET.Element) -> Optional[ET.Element]:
    """도형 스타일(fontRef)이 정한 글꼴과 글자색을 lstStyle과 같은 형태로 만든다"""
    font_ref = shape.find(f'{{*}}style/{{{A}}}fontRef')
    if font_ref is None:
        return None
    style = ET.Element(f'{{{A}}}lstStyle')
    # defPPr은 모든 단계에 적용된다
    defaults = ET.SubElement(ET.SubElement(style, f'{{{A}}}defPPr'), f'{{{A}}}defRPr')
    for color in font_ref[:1]:
        ET.SubElement(defaults, f'{{{A}}}solidFill').append(color)
    if font_ref.get('idx') in ('major', 'minor'):
        ph = placeholder_of(shape)
        # 제목은 minor 스타일을 받아도 제목 글꼴을 유지한다
        is_title = ph is not None and base_type(ph.get('type')) == 'title'
        theme_font = '+mj' if is_title or font_ref.get('idx') == 'major' else '+mn'
        ET.SubElement(defaults, f'{{{A}}}latin', typeface=f'{theme_font}-lt')
        ET.SubElement(defaults, f'{{{A}}}ea', typeface=f'{theme_font}-ea')
    return style


class PlaceholderContext:
    """슬라이드 한 장에 적용되는 레이아웃/마스터 플레이스홀더와 기본 텍스트 스타일"""

    def __init__(self, layout_xml: Optional[ET.Element] = None, master_xml: Optional[ET.Element] = None,
                 default_text_style: Optional[ET.Element] = None):
        self._layout = self._collect(layout_xml)
        self._master = self._collect(master_xml)
        self._tx_styles = master_xml.find(f'{{{P}}}txStyles') if master_xml is not None else None
        self.default_text_style = default_text_style

    @staticmethod
    def _collect(root: Optional[ET.Element]) -> List[ET.Element]:
        if root is None:
            return []
        return [el for el in root.iter() if placeholder_of(el) is not None]

    @staticmethod
    def _match(ph: ET.Element, candidates: List[ET.Element], by_index: bool) -> Optional[ET.Element]:
        """idx가 같은 도형, 같은 유형, 같은 계열 순으로 찾는다"""
        idx, ph_type = ph.get('idx'), ph.get('type')
        tests = [
            lambda other: other.get('type') == ph_type,
            lambda other: base_type(other.get('type')) == base_type(ph_type),
        ]
        if by_index and idx is not None:
            tests.insert(0, lambda other: other.get('idx') == idx)
        for test in tests:
            for candidate in candidates:
                if test(placeholder_of(candidate)):
                    return candidate
        return None

    def ancestors(self, shape: ET.Element) -> List[ET.Element]:
        """가까운 순서로 [레이아웃 도형, 마스터 도형]"""
        ph = placeholder_of(shape)
        if ph is None:
            return []
        layout = self._match(ph, self._layout, by_index=True)
        master_key = placeholder_of(layout) if layout is not None else ph
        master = self._match(master_key, self._master, by_index=False)
        return [found for found in (layout, master) if found is not None]

    def shape_properties(self, shape: ET.Element) -> Optional[ET.Element]:
        """슬라이드에 없는 위치·채우기·선·도형 모양을 상위 플레이스홀더에서 채운다"""
        own = _shape_properties(shape)
        ancestors = self.ancestors(shape)
        if own is None or not ancestors:
            return own

        merged = ET.Element(own.tag, dict(own.attrib))
        merged.extend(list(own))
        present = {_SP_PR_GROUPS.get(child.tag.split('}')[-1]) for child in own}
        if shape.find(f'{{{P}}}style') is not None:
            present |= _STYLED_GROUPS
        for ancestor in ancestors:
            inherited = _shape_properties(ancestor)
            for child in (inherited if inherited is not None else ()):
                name = child.tag.split('}')[-1]
                group = _SP_PR_GROUPS.get(name)
                # 그림 채우기의 관계 ID는 상위 파트의 것이라 여기서 해석할 수 없다
                if group and group not in present and name != 'blipFill':
                    merged.append(child)
                    present.add(group)
            if ancestor.find(f'{{{P}}}style') is not None:
                present |= _STYLED_GROUPS
        return merged

    def shape_style(self, shape: ET.Element) -> Optional[ET.Element]:
        """도형 자신 또는 상위 플레이스홀더의 p:style"""
        for candidate in [shape] + self.ancestors(shape):
            style = candidate.find(f'{{{P}}}style')
            if style is not None:
                return style
        return None

    def list_styles(self, shape: ET.Element) -> List[ET.Element]:
        """
        낮은 우선순위부터의 목록 스타일. 글꼴, 색, 크기, 굵기가 모두 이 한 순서를 따른다.
        기본 텍스트 스타일 < 마스터 텍스트 스타일 < 마스터·레이아웃 플레이스홀더 < 도형 스타일 < 자신의 lstStyle
        """
        layers = [self.default_text_style]
        ph = placeholder_of(shape)
        if ph is not None:
            ancestors = self.ancestors(shape)
            ph_type = ph.get('type')
            if ph_type is None and ancestors:
                ph_type = placeholder_of(ancestors[0]).get('type')
            if self._tx_styles is not None:
                name = {'title': 'titleStyle', 'body': 'bodyStyle'}.get(base_type(ph_type), 'otherStyle')
                layers.append(self._tx_styles.find(f'{{{P}}}{name}'))
            for ancestor in reversed(ancestors):
                layers += [_quick_style(ancestor), ancestor.find(f'{{{P}}}txBody/{{{A}}}lstStyle')]
        layers += [_quick_style(shape), shape.find(f'./*/{{{A}}}lstStyle')]
        return [layer for layer in layers if layer is not None]

    def body_properties(self, shape: ET.Element) -> List[ET.Element]:
        """낮은 우선순위부터의 bodyPr 층"""
        layers = [a.find(f'{{{P}}}txBody/{{{A}}}bodyPr') for a in reversed(self.ancestors(shape))]
        layers.append(shape.find(f'./*/{{{A}}}bodyPr'))
        return [layer for layer in layers if layer is not None]
