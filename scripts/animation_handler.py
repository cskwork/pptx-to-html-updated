#!/usr/bin/env python3
"""
Animation Extraction and CSS Mapping
생성일: 2025-01-21
설명: PowerPoint 나타내기 애니메이션을 CSS 애니메이션으로, 그림자/반사 효과를 CSS로 변환
"""

import math
from typing import Callable, Dict, List, Optional
from xml.etree import ElementTree as ET

P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'

# 나타내기(entr) 효과의 presetID → viewer.css의 키프레임
ENTRANCE_PRESETS = {
    1: 'ppt-appear', 2: 'ppt-fly', 3: 'ppt-fade', 4: 'ppt-zoom', 5: 'ppt-fade', 6: 'ppt-zoom',
    8: 'ppt-zoom', 9: 'ppt-fade', 10: 'ppt-fade', 12: 'ppt-fly', 13: 'ppt-zoom', 16: 'ppt-split',
    17: 'ppt-zoom', 18: 'ppt-wipe', 21: 'ppt-spin', 22: 'ppt-wipe', 23: 'ppt-zoom', 26: 'ppt-bounce',
    31: 'ppt-spin', 37: 'ppt-rise', 42: 'ppt-rise', 45: 'ppt-spin', 47: 'ppt-descend',
    49: 'ppt-spin', 53: 'ppt-zoom'
}
# presetSubtype 비트: 1 위, 2 오른쪽, 4 아래, 8 왼쪽
DIRECTIONS = ((8, 'left'), (2, 'right'), (1, 'top'), (4, 'bottom'))
CLICK_PAUSE_MS = 250
DEFAULT_DURATION_MS = 500


class AnimationHandler:
    """PowerPoint 애니메이션과 효과를 CSS로 변환하는 클래스"""

    def __init__(self, ns: Dict[str, str], logger, resolve_color: Callable[[ET.Element], Optional[str]]):
        self.ns = ns
        self.logger = logger
        self.resolve_color = resolve_color

    def extract_slide_animations(self, slide_xml: ET.Element) -> Dict[str, Dict]:
        """
        도형 ID별 나타내기 효과. 클릭을 기다리지 않고 원래 순서대로 이어서 재생하도록
        시작 시각을 계산한다. 같은 도형에 효과가 여러 개면 첫 번째를 쓴다.
        """
        effects: Dict[str, Dict] = {}
        skipped = 0
        previous_start = previous_end = 0

        for node in slide_xml.iterfind('p:timing//p:cTn[@presetClass]', self.ns):
            effect = self._parse_effect(node)
            if effect is None:
                skipped += 1
                continue
            trigger = node.get('nodeType')
            if trigger == 'withEffect':
                start = previous_start
            elif trigger == 'clickEffect' and previous_end:
                start = previous_end + CLICK_PAUSE_MS
            else:
                start = previous_end
            effect['delay'] += start
            previous_start, previous_end = start, max(previous_end, effect['delay'] + effect['duration'])
            effects.setdefault(effect.pop('shape_id'), effect)

        if skipped:
            self.logger.debug(f'{skipped} emphasis, exit or motion effect(s) not animated')
        return effects

    def _parse_effect(self, node: ET.Element) -> Optional[Dict]:
        target = node.find('.//p:spTgt', self.ns)
        if node.get('presetClass') != 'entr' or target is None:
            return None

        durations = [self._milliseconds(child.get('dur')) for child in node.iter(f'{P}cTn') if child is not node]
        subtype = self._milliseconds(node.get('presetSubtype')) or 0
        condition = node.find('p:stCondLst/p:cond', self.ns)
        name = ENTRANCE_PRESETS.get(self._milliseconds(node.get('presetID')), 'ppt-fade')
        duration = max([d for d in durations if d is not None], default=0)
        return {
            'shape_id': target.get('spid', ''),
            'name': name,
            'direction': next((side for bit, side in DIRECTIONS if subtype & bit), 'bottom'),
            'duration': 1 if name == 'ppt-appear' else max(duration, 1) if duration > 1 else DEFAULT_DURATION_MS,
            'delay': (self._milliseconds(condition.get('delay')) or 0) if condition is not None else 0
        }

    @staticmethod
    def _milliseconds(raw: Optional[str]) -> Optional[int]:
        """'indefinite'처럼 숫자가 아닌 값은 None"""
        try:
            return int(raw)
        except (TypeError, ValueError):
            return None

    # === 그림자와 반사 ===

    def apply_shadow_effects(self, sp_pr: Optional[ET.Element]) -> Optional[Dict]:
        """그림자를 {x, y, blur, color, inset} (px)로 변환"""
        effects = sp_pr.find('a:effectLst', self.ns) if sp_pr is not None else None
        if effects is None:
            return None
        for tag, inset in (('a:outerShdw', False), ('a:innerShdw', True)):
            shadow = effects.find(tag, self.ns)
            if shadow is not None:
                return self._parse_shadow(shadow, inset)
        return None

    def _parse_shadow(self, shadow: ET.Element, inset: bool) -> Dict:
        def emu_px(name: str) -> float:
            return int(shadow.get(name, '0')) / 914400 * 96

        angle = math.radians(int(shadow.get('dir', '0')) / 60000)
        distance = emu_px('dist')
        return {
            'x': round(distance * math.cos(angle), 2),
            'y': round(distance * math.sin(angle), 2),
            'blur': round(emu_px('blurRad'), 2),
            'color': self.resolve_color(shadow) or '#00000066',
            'inset': inset
        }

    def apply_reflection_effects(self, sp_pr: Optional[ET.Element]) -> Optional[str]:
        """반사 효과 (WebKit 전용 box-reflect로 근사)"""
        if sp_pr is None or sp_pr.find('a:effectLst/a:reflection', self.ns) is None:
            return None
        return "-webkit-box-reflect: below 2px linear-gradient(transparent, rgba(255,255,255,0.3))"


def shadow_css(shadow: Dict, follows_outline: bool, line_width: float = 0.0) -> str:
    """사각형은 box-shadow, 윤곽이 있는 도형과 그림은 drop-shadow로 그린다"""
    offsets = f"{shadow['x']}px {shadow['y']}px"
    if follows_outline and not shadow['inset']:
        # drop-shadow의 값은 표준편차라 box-shadow 흐림 값의 절반이 같은 크기다
        return f"filter: drop-shadow({offsets} {shadow['blur'] / 2:.2f}px {shadow['color']})"
    # 테두리의 바깥쪽 절반은 상자 밖에 있으므로 그림자도 그만큼 넓힌다
    spread = f" {line_width / 2:.2f}px" if line_width and not shadow['inset'] else ''
    return f"box-shadow: {'inset ' if shadow['inset'] else ''}{offsets} {shadow['blur']}px{spread} {shadow['color']}"


def animation_css(effect: Dict) -> List[str]:
    """요소에 붙일 CSS 변수. 키프레임과 재생 조건은 viewer.css에 있다."""
    vectors = {'left': (-1, 0), 'right': (1, 0), 'top': (0, -1), 'bottom': (0, 1)}
    clips = {'left': '0 100% 0 0', 'right': '0 0 0 100%', 'top': '0 0 100% 0', 'bottom': '100% 0 0 0'}
    x, y = vectors[effect['direction']]
    return [
        f"--anim-name: {effect['name']}",
        f"--anim-duration: {effect['duration']}ms",
        f"--anim-delay: {effect['delay']}ms",
        f"--anim-x: {x}",
        f"--anim-y: {y}",
        f"--anim-clip: {clips[effect['direction']]}"
    ]
