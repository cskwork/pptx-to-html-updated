"""
텍스트 서식 상속 규칙

PowerPoint 텍스트는 대부분 서식을 직접 갖지 않는다. 마스터의 제목/본문 스타일, 마스터와
레이아웃 플레이스홀더, 도형 자신의 lstStyle 순으로 겹쳐서 값이 정해진다. 이 모듈은 그 층을
하나의 pPr/bodyPr 엘리먼트로 합치는 일만 한다.
"""

from typing import Iterable, List, Optional, Tuple
from xml.etree import ElementTree as ET

A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
MAX_LEVEL = 9

# 같은 묶음의 자식은 동시에 존재할 수 없으므로 위층이 아래층을 대체한다
_CHILD_GROUPS = {
    'buNone': 'bullet', 'buAutoNum': 'bullet', 'buChar': 'bullet', 'buBlip': 'bullet',
    'buClrTx': 'bullet-color', 'buClr': 'bullet-color',
    'buSzTx': 'bullet-size', 'buSzPct': 'bullet-size', 'buSzPts': 'bullet-size',
    'buFontTx': 'bullet-font', 'buFont': 'bullet-font',
    'noFill': 'fill', 'solidFill': 'fill', 'gradFill': 'fill', 'blipFill': 'fill', 'pattFill': 'fill',
    'noAutofit': 'autofit', 'normAutofit': 'autofit', 'spAutoFit': 'autofit',
}

# 기호 폰트의 글머리표는 그 폰트가 없는 기기에서 엉뚱한 글자로 보인다
_SYMBOL_BULLETS = {
    'wingdings': {
        '§': '▪', 'ü': '✓', 'Ø': '➢', 'q': '❑', 'v': '❖', 'l': '●', 'n': '■', 'u': '◆',
        'à': '→', 'o': '□', 'ð': '⇨', 'F': '☞', 'û': '✗', 'w': '⬥', '¡': '○', 'r': '❑',
    },
    'symbol': {'·': '•', '®': '→', 'Þ': '⇒', '¨': '♦'},
}


def _local(tag: str) -> str:
    return tag.split('}')[-1]


def _overlay(base: ET.Element, layer: ET.Element) -> None:
    """layer의 속성과 자식을 base 위에 덮어쓴다"""
    base.attrib.update(layer.attrib)
    for child in layer:
        name = _local(child.tag)
        group = _CHILD_GROUPS.get(name, name)
        existing = [c for c in base if _CHILD_GROUPS.get(_local(c.tag), _local(c.tag)) == group]
        if name == 'defRPr' and existing:
            _overlay(existing[0], child)
            continue
        for old in existing:
            base.remove(old)
        if name == 'defRPr':
            # 이후 층이 값을 덮어쓰므로 원본 XML 대신 사본을 쓴다
            copy = ET.Element(child.tag)
            _overlay(copy, child)
            child = copy
        base.append(child)


def merge_layers(tag: str, layers: Iterable[Optional[ET.Element]]) -> ET.Element:
    """우선순위가 낮은 층부터 겹쳐 새 엘리먼트를 만든다. 입력은 바꾸지 않는다."""
    merged = ET.Element(f'{{{A}}}{tag}')
    for layer in layers:
        if layer is not None:
            _overlay(merged, layer)
    return merged


def level_layers(list_styles: Iterable[Optional[ET.Element]], level: int) -> List[ET.Element]:
    """목록 스타일들에서 해당 단계(0부터)의 문단 속성만 순서대로 고른다"""
    index = min(max(level, 0), MAX_LEVEL - 1) + 1
    layers = []
    for style in list_styles:
        if style is None:
            continue
        for name in ('defPPr', f'lvl{index}pPr'):
            found = style.find(f'{{{A}}}{name}')
            if found is not None:
                layers.append(found)
    return layers


def autofit_scale(body_pr: Optional[ET.Element]) -> Tuple[float, float]:
    """'텍스트를 도형에 맞춤'의 (글자 배율, 줄 간격 배율)"""
    fit = body_pr.find(f'{{{A}}}normAutofit') if body_pr is not None else None
    if fit is None:
        return 1.0, 1.0

    def ratio(name: str, default: int) -> float:
        raw = fit.get(name, str(default))
        try:
            return float(raw.rstrip('%')) / (100 if raw.endswith('%') else 100000)
        except ValueError:
            return default / 100000

    return ratio('fontScale', 100000), 1.0 - ratio('lnSpcReduction', 0)


def readable_bullet(char: str, font: Optional[str]) -> Tuple[str, Optional[str]]:
    """기호 폰트 글머리표를 같은 모양의 유니코드 글자로 바꾼다"""
    table = _SYMBOL_BULLETS.get((font or '').strip().lower())
    if table is None or not char:
        return char, font
    code = ord(char[0])
    if 0xF000 <= code <= 0xF0FF:
        char = chr(code - 0xF000)
    return table.get(char, '•'), None
