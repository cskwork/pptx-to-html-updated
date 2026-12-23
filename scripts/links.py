"""하이퍼링크 규칙: 슬라이드 이동과 외부 주소를 구분하고 실행 가능한 주소를 막는다."""

import html
import re
from typing import Dict, Optional
from urllib.parse import quote

SAFE_SCHEMES = {'http', 'https', 'mailto', 'tel', 'ftp', 'ftps', 'sms'}
_SCHEME = re.compile(r'^([a-z][a-z0-9+.\-]*):', re.IGNORECASE)
_JUMP = re.compile(r'jump=(\w+)')


def safe_external_url(target: Optional[str]) -> Optional[str]:
    """브라우저에서 열어도 되는 주소만 돌려준다 (javascript:, data:, 로컬 파일은 None)"""
    # 브라우저는 스킴 안의 제어 문자와 공백을 무시하므로 검사 전에 제거한다
    cleaned = re.sub(r'[\x00-\x20\x7f]+', lambda m: '%20' if m.group() == ' ' else '', (target or '').strip())
    if not cleaned:
        return None
    scheme = _SCHEME.match(cleaned)
    # 스킴이 없는 외부 대상(report.docx, \\server\file)은 만든 사람의 컴퓨터에 있는 파일이다
    if not cleaned.startswith('#') and (scheme is None or scheme.group(1).lower() not in SAFE_SCHEMES):
        return None
    return cleaned


def slide_jump(action: str, current: int, total: int) -> Optional[int]:
    """ppaction://hlinkshowjump 동작을 슬라이드 번호로 해석"""
    match = _JUMP.search(action or '')
    if not match:
        return None
    return {
        'nextslide': min(total, current + 1),
        'previousslide': max(1, current - 1),
        'firstslide': 1,
        'lastslide': total,
    }.get(match.group(1).lower())


def anchor_attributes(link: Dict) -> str:
    """링크 정보를 <a> 속성 문자열로 변환"""
    if link.get('slide'):
        return f'href="?slide={link["slide"]}" data-goto="{link["slide"]}"'
    return f'href="{html.escape(link["url"], quote=True)}" target="_blank" rel="noopener noreferrer"'


def file_url(name: str) -> str:
    """파일 이름을 HTML 속성에 넣을 수 있는 상대 URL로 변환 (공백, #, 한글 포함)"""
    return html.escape(quote(name, safe="/()!~*'"), quote=True)
