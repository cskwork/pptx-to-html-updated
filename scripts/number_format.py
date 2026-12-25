"""
엑셀 표시 형식(예: ₩#,##0, 0.00%, #,##0.0"억")을 읽는다.

parse_number_format()은 형식을 양수, 음수, 0의 구역 목록으로 바꾼다. 같은 목록을 이 파일의 show_number()와
viewer/chart_labels.js의 showNumber()가 함께 쓴다. 구역 하나는 다음과 같다.
  before, after   숫자 앞뒤의 글자 (통화 기호, 단위, %)
  scale           값에 곱할 수 (%는 100, 끝에 붙은 쉼표 하나는 0.001)
  min, max        소수 자릿수. max가 없으면 숫자 없이 글자만 보인다
  whole, group    정수 부분의 최소 자릿수, 천 단위 쉼표
"""

import re
from decimal import ROUND_HALF_UP, Context, Decimal
from typing import Dict, List, Optional

PERCENT = [{'before': '', 'after': '%', 'scale': 100, 'min': 0, 'max': 0, 'whole': 1, 'group': False}]
_TOKEN = re.compile(
    r'"(?P<quoted>[^"]*)"|\\(?P<escaped>.)|_.|\*.|\[\$(?P<currency>[^\]\-]*)[^\]]*\]'
    r'|\[(?:black|blue|cyan|green|magenta|red|white|yellow|color ?\d+)\]'
    r'|(?P<general>general)|(?P<mask>[0#?.,]+)|(?P<other>.)', re.IGNORECASE | re.DOTALL)
_MASK = re.compile(r'([0#?,]*)(?:\.([0#?]*))?(,*)')
# 날짜와 시간, 지수, 분수, 조건은 숫자와 글자만으로 옮길 수 없다
_UNSUPPORTED = set('dmyhsegbDMYHSEGB[]/@')
EXACT_DIGITS = 15


class UnsupportedFormat(ValueError):
    """숫자와 앞뒤 글자만으로 옮길 수 없는 표시 형식"""


def _sections(code: str) -> List[str]:
    """따옴표와 역슬래시 뒤의 글자를 지키면서 ;로 나눈다"""
    parts, current = [], ''
    for piece in re.findall(r'"[^"]*"|\\.|\[[^\]]*\]|.', code, flags=re.DOTALL):
        if piece == ';':
            parts.append(current)
            current = ''
        else:
            current += piece
    return parts + [current]


def _section(code: str) -> Dict:
    text = {'before': '', 'after': ''}
    side, scale, digits = 'before', 1.0, None
    for token in _TOKEN.finditer(code):
        literal = token.group('quoted') or token.group('escaped') or token.group('currency')
        if token.group('general') or token.group('mask'):
            if digits is not None:
                raise UnsupportedFormat(code)
            side = 'after'
            if token.group('general'):
                digits = {'min': 0, 'max': 10, 'whole': 1, 'group': False}
                continue
            mask = _MASK.fullmatch(token.group())
            if mask is None:
                raise UnsupportedFormat(code)
            whole, fraction, thousands = mask.group(1), mask.group(2) or '', mask.group(3)
            scale /= 1000 ** (len(thousands) + len(whole) - len(whole.rstrip(',')))
            whole = whole.rstrip(',')
            digits = {'min': fraction.rfind('0') + 1, 'max': len(fraction), 'whole': whole.count('0'), 'group': ',' in whole}
        elif token.group('other'):
            literal = token.group('other')
            if literal in _UNSUPPORTED:
                raise UnsupportedFormat(code)
            if literal == '%':
                scale *= 100
        if literal:
            text[side] += literal
    return {**text, 'scale': round(scale, 12), **digits} if digits else text


def parse_number_format(code: Optional[str]) -> Optional[List[Dict]]:
    """표시 형식 → 구역 목록. 형식이 없거나 General이면 None. 옮길 수 없으면 UnsupportedFormat."""
    if not code or code.strip().lower() == 'general':
        return None
    parts = _sections(code)[:3]
    if '@' in parts[-1]:
        parts.pop()  # 글자에만 쓰는 구역
    return [_section(part) for part in parts] or None


def choose_section(value: float, sections: Optional[List[Dict]]) -> Dict:
    """값에 맞는 구역. 음수 구역이 따로 없으면 앞에 빼기 부호를 붙인다."""
    plain = {'before': '-' if value < 0 else '', 'after': '', 'scale': 1, 'min': 0, 'max': 10, 'whole': 1, 'group': True}
    if not sections:
        return plain
    if value < 0 and len(sections) > 1:
        return sections[1]
    if value == 0 and len(sections) > 2:
        return sections[2]
    return {**sections[0], 'before': f"{plain['before']}{sections[0]['before']}"}


def show_number(value: float, sections: Optional[List[Dict]], exact: bool = True) -> str:
    """
    값을 형식대로 쓴다. exact이면 통화 기호, 단위, %는 그대로 두고 소수는 줄이지 않는다.
    표는 원래 숫자를 확인하는 곳이라 exact를 쓴다.
    """
    section = choose_section(value, sections)
    if 'max' not in section:
        text = section['before'] + section['after']
        return text if text or not exact else show_number(value, None)
    number = Context(prec=EXACT_DIGITS).create_decimal(abs(Decimal(repr(float(value)))) * Decimal(str(section['scale'])))
    needed = max(0, -number.normalize().as_tuple().exponent)
    places = max(section['min'], needed if exact else min(needed, section['max']))
    digits = f"{number.quantize(Decimal(1).scaleb(-places), ROUND_HALF_UP, Context(prec=60)):{',' if section['group'] else ''}f}"
    if not exact and section['whole'] == 0:
        digits = re.sub(r'^0(?=\.|$)', '', digits)
    elif len(digits.split('.')[0]) < section['whole']:
        digits = digits.zfill(section['whole'] + len(digits) - len(digits.split('.')[0]))
    return f"{section['before']}{digits}{section['after']}"
