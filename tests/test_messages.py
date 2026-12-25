"""사용자에게 보이는 문구가 모두 한국어로도 있는지 확인한다"""

import ast
import json
import re
from pathlib import Path

from messages import KOREAN, translate

SCRIPTS = Path(__file__).resolve().parent.parent / 'scripts'


def reported_messages():
    """logger.warning/error/critical과 InputError에 직접 쓴 문구"""
    for path in SCRIPTS.glob('*.py'):
        for node in ast.walk(ast.parse(path.read_text(encoding='utf-8'))):
            if not isinstance(node, ast.Call) or not node.args or path.name in ('logger.py', 'messages.py'):
                continue
            name = node.func.attr if isinstance(node.func, ast.Attribute) else getattr(node.func, 'id', '')
            if name in ('warning', 'error', 'critical', 'InputError'):
                options = [node.args[0].body, node.args[0].orelse] if isinstance(node.args[0], ast.IfExp) else [node.args[0]]
                yield from (option.value for option in options if isinstance(option, ast.Constant))
                # 값을 문구에 바로 끼워 넣으면 번역할 수 없다
                assert name == 'InputError' or not any(isinstance(option, ast.JoinedStr) for option in options), (path.name, node.lineno)


def test_every_message_has_a_korean_version_with_the_same_values():
    messages = set(reported_messages())
    assert len(messages) > 20
    assert not messages - set(KOREAN)
    for english, korean in KOREAN.items():
        assert set(re.findall(r'{(\w+)}', english)) == set(re.findall(r'{(\w+)}', korean)), english


def test_names_with_braces_are_kept():
    assert translate('A video is linked, not stored in the deck: {name}', 'ko', name='{a}.mp4').endswith('{a}.mp4')


def test_web_converter_answers_in_both_languages(tmp_path):
    from browser_entry import convert_for_browser
    broken = tmp_path / 'broken.pptx'
    broken.write_bytes(b'not a deck')
    error = json.loads(convert_for_browser(str(broken), str(tmp_path / 'work')))['error']
    assert '파워포인트' in error['ko'] and 'not a PowerPoint' in error['en']
